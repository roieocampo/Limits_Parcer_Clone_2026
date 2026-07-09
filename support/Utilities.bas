Attribute VB_Name = "Utilities"
Option Explicit
Public DATA_ARR() As String
Public DATA_ARR_LineNum() As String
Public Limit_Array() As String
Public VAR2DLOG_ORIG As String
Public NEGATED_LIMITS As Boolean
Public LAST_LINE_SEARCHED As Long
Public LOADED_SUBS() As String

Public Function copy_program_file(ByVal dir As String, ByVal filename As String)
    
    On Error Resume Next
    Dim x As Scripting.FileSystemObject
    Set x = CreateObject("scripting.filesystemobject")
    
    If DEBUG_RUN = False Then
            'Delete any existing file and replace with the current one
            Kill ("\\ADGTusr1\local Files\ENGINEER\jpalon\programs\" & filename)
            'Copy this version to L:\ drive
            x.GetFile(dir & "\" & filename).Copy "\\ADGTusr1\local Files\ENGINEER\jpalon\programs\" & filename
    End If

End Function

Public Function Notify_Julz(ByVal SaveAsUI As Boolean, Cancel As Boolean, ByVal log1 As String, ByVal log2 As String)
    
    On Error GoTo Err_Handler
    Dim Outlook As Object, EMail As Object
    Set Outlook = CreateObject("Outlook.Application")
    Set EMail = Outlook.CreateItem(0)
    With EMail
        .To = "julius.palon@analog.com"    '. Change the email in quotes if responsibilities change
        .CC = ""
        .BCC = ""
        .Subject = "LTX Limits Parser Notification"
        '.Body = "Hi Julius," & vbCrLf & vbCrLf & "Someone has used your parser. Please see the log below:" & vbCrLf & vbCrLf & log1 + log2 & vbCrLf & vbCrLf & "Regards," & vbCrLf & "LTX Limits Parser"
        .body = log1 + log2
        .Send '.Send to skip preview .Display to preview email
    End With
    
Err_Handler:
    Set EMail = Nothing
    Set Outlook = Nothing
    
End Function
'Public Function Send_Email_via_SMTP(ByVal body As String)
'
'    Dim CDO_Mail As Object
'    Dim CDO_Config As Object
'    Dim SMTP_Config As Variant
'    Dim strSubject As String
'    Dim strFrom As String
'    Dim strTo As String
'    Dim strCc As String
'    Dim strBcc As String
'    Dim strBody As String
'
'    strSubject = "LTX Parser Execution Log"
'    strFrom = "julius.palon@yahoo.com"
'    strTo = "julius.palon@analog.com"
'    strCc = ""
'    strBcc = ""
'    strBody = body
'
'    Set CDO_Mail = CreateObject("CDO.Message")
'    On Error GoTo Error_Handling
'
'    Set CDO_Config = CreateObject("CDO.Configuration")
'    CDO_Config.Load -1
'
'    Set SMTP_Config = CDO_Config.Fields
'
'    With SMTP_Config
'     .item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
'     .item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = "smtp.mail.yahoo.com"
'     .item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1
'     .item("http://schemas.microsoft.com/cdo/configuration/sendusername") = "julius.palon@yahoo.com"
'     .item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = "password"
'     .item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = 465
'     .item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = True
'     .Update
'    End With
'
'    With CDO_Mail
'     Set .Configuration = CDO_Config
'    End With
'
'    CDO_Mail.Subject = strSubject
'    CDO_Mail.From = strFrom
'    CDO_Mail.To = strTo
'    CDO_Mail.TextBody = strBody
'    CDO_Mail.CC = strCc
'    CDO_Mail.BCC = strBcc
'    CDO_Mail.Send
'
'End Function

Public Function Add_Unit(ByVal str_in As String, str_out As String)

    If IsNumeric(str_in) = True And str_in <> "0" Then
        If InStr(1, str_in, "(") = 0 And InStr(1, str_in, ")") = 0 Then
            If UNIT2DLOG = "MA" Or UNIT2DLOG = "UA" Or UNIT2DLOG = "NA" Or UNIT2DLOG = "PA" Then
                str_out = str_in & "A"
            ElseIf UNIT2DLOG = "MV" Or UNIT2DLOG = "UV" Or UNIT2DLOG = "NV" Then
                str_out = str_in & "V"
            ElseIf UNIT2DLOG = "MS" Or UNIT2DLOG = "US" Or UNIT2DLOG = "NS" Or UNIT2DLOG = "PS" Then
                str_out = str_in & "S"
            ElseIf UNIT2DLOG = "KOHMS" Or UNIT2DLOG = "KOHM" Or UNIT2DLOG = "MOHMS" Or UNIT2DLOG = "MOHM" Or UNIT2DLOG = "GOHMS" Or UNIT2DLOG = "GOHM" Then
                str_out = str_in & "OHM"
            ElseIf UNIT2DLOG = "KHZ" Or UNIT2DLOG = "MHZ" Or UNIT2DLOG = "GHZ" Then
                str_out = str_in & "HZ"
            Else
                str_out = str_in
            End If
        End If
    Else
        str_out = str_in
    End If

End Function

'1.1.7.3
Public Function Remove_Parentheses(ByVal str_in As String, str_out As String)
    
    'if string starts with ( and ends with )
    If InStr(1, str_in, "(") = 1 And InStr(1, str_in, ")") = Len(str_in) Then
        'Remove the 1st ( and last )
        str_out = Mid(str_in, 2, Len(str_in) - 2)
    End If
    
End Function

Public Function Validate_Tnum(ByVal tnum As String) As String
    
    Dim tnum_temp As String

    If InStr(1, tnum, "TNUM") > 0 Then
        tnum = Replace(tnum, "TNUM", TNUM_1ST)
    End If
    
    tnum_temp = CStr(Evaluate(tnum))
    
    If IsNumeric(tnum_temp) = True Then
        Validate_Tnum = tnum_temp
    Else
        'look for variables
        Validate_Tnum = tnum 'bring back to orig, still for debug
    End If

End Function

Public Function Mark_Lines_ON_func(ByVal strline As String, ByVal line_array As Variant)

    On Error Resume Next
    ' ON offset GOTO address0,address1...addressN
    ' Offset - is a variable/constant which specifies which Address# to use (0-N).
    ' Addresses - are labels which specify where to go.

    ' 13140    ON MODE2 THEN GO TO 13150,13210,13270
    ' 13150    Rem@#LB THREEWS
    ' 13160    B3=3.3V \ REM           VOUT TARGET
    ' 13170    B4=33.8MV \ REM         VOUT TRIM LSB
    ' 13180    S(1,1)=3.063V \ S(1,2)=3.356V \ REM       PRE-TRIM VOUT
    ' 13190    S(2,1)=3.248V \ S(2,2)=3.352V \ REM        POST-TRIM VOUT
    ' 13200    GoTo 13320
    
    Dim a As Integer, b As Integer, C As Integer, d As Integer, e As Integer, f As Integer, g As Integer
    Dim x As Long, Mode As String, goto_lines() As String, h As Integer, i As Integer, j As Integer, k As Integer
    Dim Mode1 As String, Mode2 As String, Mode3 As String, Mode4 As String, l As Integer, m As Integer, offset As Integer
    Dim str_array() As String, o As Integer, var_sel As String, var_val As String, Line As String, counter As Integer, not_mode As Boolean '1.1.2.5
    Dim temp_str As String

    'strline = "13140    ON MODE2 THEN GO TO 13150,13210,13270,13290,14010,15980,16000,17000"
    'strline = " ON MODE3+1 THEN GO SUB 13120,13540,13960,14370 \ REM   LIMITS"
    'strline = "20890    ON N THEN GO TO 20930,21030,21030,21230,21130,21230,21230,21330"
    
    k = 0
    offset = 0

    not_mode = False '1.1.2.5

    ' Detect if the line has ON, MODE or VAR, THEN, GO, TO, ","
    a = InStr(1, strline, " ON ")
    b = InStr(1, strline, " MODE1") Or InStr(1, strline, " MODE2") Or InStr(1, strline, " MODE3") Or InStr(1, strline, " MODE4")
    C = InStr(1, strline, " THEN ")
    d = InStr(1, strline, " GO ")
    e = InStr(1, strline, " TO ")
    f = InStr(1, strline, ",")
    m = InStr(1, strline, " SUB")
    
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    '1.1.2.5 - if a different variable is used instead of MODE
    'ON M9 THEN GO SUB 50000,50500,51000,52000,52500
    'get the variable
    If a > 0 And b = 0 And C > 0 And d > 0 And f > 0 And (m > 0 Or e > 0) Then
        not_mode = True
        str_array = Split(strline)
        For o = 0 To UBound(str_array)
            If str_array(o) <> "" Then
                If str_array(o) = "ON" Or b > 0 Then b = b + 1
            End If
            If b = 2 Then 'variable found
                var_sel = str_array(o)
                Exit For
            End If
        Next o
    End If
    'Find the value of the var_sel
    If var_sel <> "" Then
        counter = 0
        For o = 0 To UBound(line_array)
            Line = Trim(line_array(o))
            REM_Check (Line)
                For b = 0 To UBound(VALID_STR)
                    If InStr(1, VALID_STR(b), var_sel & "=") > 0 And InStr(1, VALID_STR(b), " IF ") = 0 And InStr(1, VALID_STR(b), " THEN ") = 0 Then
                        'remove "=" going to the left
                        var_val = Mid(VALID_STR(b), InStr(1, VALID_STR(b), "=") + 1, Len(VALID_STR(b)) - InStr(1, VALID_STR(b), "="))
                        counter = 500
                        Exit For
                    End If
                Next b
            counter = counter + 1
            If counter > 500 Then Exit For
            DoEvents
        Next o
    End If
    If IsNumeric(var_val) = False And var_val <> "" Then 'find the actual value
        counter = 0
        For o = 0 To UBound(line_array)
            Line = Trim(line_array(o))
            REM_Check (Line)
                For b = 0 To UBound(VALID_STR)
                    If InStr(1, VALID_STR(b), var_val & "=") > 0 And InStr(1, VALID_STR(b), " IF ") = 0 And InStr(1, VALID_STR(b), " THEN ") = 0 Then
                        'remove "=" going to the left
                        var_val = Mid(VALID_STR(b), InStr(1, VALID_STR(b), "=") + 1, Len(VALID_STR(b)) - InStr(1, VALID_STR(b), "="))
                        counter = 500
                        Exit For
                    End If
                Next b
            counter = counter + 1
            If counter > 500 Then Exit For
            DoEvents
        Next o
    End If
     
    If not_mode = True Then b = InStr(1, strline, var_sel) 'get the location of the variable when mode is not present
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    
    If e = 0 And m > 0 Then e = m
    
    If f > 0 Then g = InStr(f + 1, strline, ",")
    If g > 0 Then h = InStr(g + 1, strline, ",")
    If h > 0 Then i = InStr(h + 1, strline, ",")
    If i > 0 Then j = InStr(i + 1, strline, ",")
       
    'if mode is present
    If f > e And e > d And d > C And C > b And b > a Then
        'get what mode is it
        Mode = Trim(Mid(strline, b, C - b))
        If InStr(1, Mode, "+") > 0 Then
            'get the offset
            offset = CInt(Mid(Mode, InStr(1, Mode, "+") + 1, Len(Mode) - InStr(1, Mode, "+")))
            Mode = Mid(Mode, 1, InStr(1, Mode, "+") - 1)
        End If
        
        '1.1.6.1 - simplify splitting of GOTO or SUB line numbers and make it more versatile (no more goto line limit)
        temp_str = Trim(Mid(strline, e + 4, Len(strline) - e - 3))
        goto_lines = Split(temp_str, ",")
        For o = 0 To UBound(goto_lines)
            goto_lines(o) = Trim(goto_lines(o))
        Next o
        
'        'get the lines to go to, 1st linenum
'        If f > 0 Then
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, e + 4, f - (e + 4)))
'            k = k + 1
'        Else
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, e + 4, f - e))
'            k = k + 1
'        End If
'
'        'get the lines to go to, 2nd linenum
'        If g > 0 Then
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, f + 1, g - (f + 1)))
'            k = k + 1
'        Else
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, f + 1, Len(strline) - f))
'            GoTo BYPASS_SEARCH
'        End If
'
'        'get the lines to go to, 3rd linenum
'        If h > 0 Then
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, g + 1, h - (g + 1)))
'            k = k + 1
'        Else
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, g + 1, Len(strline) - g))
'            GoTo BYPASS_SEARCH
'        End If
'
'        'get the lines to go to, 4th linenum
'        If i > 0 Then
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, h + 1, i - (h + 1)))
'            k = k + 1
'        Else
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, h + 1, Len(strline) - h))
'            GoTo BYPASS_SEARCH
'        End If
'        'get the lines to go to, 5th linenum
'        If j > 0 Then
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, i + 1, j - (i + 1)))
'            k = k + 1
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, j + 1, Len(strline) - j))
'            k = k + 1
'        Else
'            ReDim Preserve goto_lines(k)
'            goto_lines(k) = Trim(Mid(strline, i + 1, Len(strline) - i))
'        End If
        
BYPASS_SEARCH:
    
        If Mode = "MODE1" Then
            Mode1 = parser_main.mode1_select.value
            If Mode1 <> "" And Mode1 <> "ALL" Then
                Mode1 = CStr(CInt(Mode1) + offset)
                For l = 0 To UBound(goto_lines)
                    'If (l + 1) < CInt(Mode1) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")
                    'If (l + 1) < CInt(Mode1) And m > 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "SUB")
                    If ((l + 1) < CInt(Mode1)) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")  '1.1.3.2
                    If ((l + 1) < CInt(Mode1) Or (l + 1) > CInt(Mode1)) And m > 0 Then
                        If (l + 2) > UBound(goto_lines) Then
                            Call mark_filtered_modes(goto_lines(l), line_array) '1.1.4.0
                        Else
                            Call mark_filtered_modes(goto_lines(l), line_array, goto_lines(l + 2)) '1.1.4.0
                        End If
                    End If
                Next l
            End If
        ElseIf Mode = "MODE2" Then
            Mode2 = parser_main.mode2_select.value
            If Mode2 <> "" And Mode2 <> "ALL" Then
                Mode2 = CStr(CInt(Mode2) + offset)
                For l = 0 To UBound(goto_lines)
                    'If (l + 1) < CInt(Mode2) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")
                    'If (l + 1) < CInt(Mode2) And m > 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "SUB")
                    If ((l + 1) < CInt(Mode2)) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")  '1.1.3.2
                    If ((l + 1) < CInt(Mode2) Or (l + 1) > CInt(Mode2)) And m > 0 Then
                        If (l + 2) > UBound(goto_lines) Then
                            Call mark_filtered_modes(goto_lines(l), line_array) '1.1.4.0
                        Else
                            Call mark_filtered_modes(goto_lines(l), line_array, goto_lines(l + 2)) '1.1.4.0
                        End If
                    End If
                Next l
            End If
        ElseIf Mode = "MODE3" Then
            Mode3 = parser_main.mode3_select.value
            If Mode3 <> "" And Mode3 <> "ALL" Then
                Mode3 = CStr(CInt(Mode3) + offset)
                For l = 0 To UBound(goto_lines)
                    'If (l + 1) < CInt(Mode3) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")
                    'If (l + 1) < CInt(Mode3) And m > 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "SUB")
                    If ((l + 1) < CInt(Mode3)) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")  '1.1.3.2
                    If ((l + 1) < CInt(Mode3) Or (l + 1) > CInt(Mode3)) And m > 0 Then
                        If (l + 2) > UBound(goto_lines) Then
                            Call mark_filtered_modes(goto_lines(l), line_array) '1.1.4.0
                        Else
                            Call mark_filtered_modes(goto_lines(l), line_array, goto_lines(l + 2)) '1.1.4.0
                        End If
                    End If
                Next l
            End If
        ElseIf Mode = "MODE4" Then
            Mode4 = parser_main.mode4_select.value
            If Mode4 <> "" And Mode4 <> "ALL" Then
                Mode4 = CStr(CInt(Mode4) + offset)
                For l = 0 To UBound(goto_lines)
                    'If (l + 1) < CInt(Mode4) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")
                    'If (l + 1) < CInt(Mode4) And m > 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "SUB")
                    If ((l + 1) < CInt(Mode4)) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")  '1.1.3.2
                    If ((l + 1) < CInt(Mode4) Or (l + 1) > CInt(Mode4)) And m > 0 Then
                        If (l + 2) > UBound(goto_lines) Then
                            Call mark_filtered_modes(goto_lines(l), line_array) '1.1.4.0
                        Else
                            Call mark_filtered_modes(goto_lines(l), line_array, goto_lines(l + 2)) '1.1.4.0
                        End If
                    End If
                Next l
            End If
        ElseIf var_sel <> "" And IsNumeric(var_val) = True Then '1.1.2.5
            var_val = CStr(CInt(var_val) + offset)
            For l = 0 To UBound(goto_lines)
                'If (l + 1) < CInt(var_val) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")
                'If (l + 1) < CInt(var_val) And m > 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "SUB")
                If ((l + 1) < CInt(var_val)) And InStr(1, strline, " SUB ") = 0 Then Call mark_filtered_modes(goto_lines(l), line_array, "GOTO")   '1.1.3.2
                If ((l + 1) < CInt(var_val) Or (l + 1) > CInt(var_val)) And m > 0 Then
                        If (l + 2) > UBound(goto_lines) Then
                            Call mark_filtered_modes(goto_lines(l), line_array) '1.1.4.0
                        Else
                            Call mark_filtered_modes(goto_lines(l), line_array, goto_lines(l + 2)) '1.1.4.0
                        End If
                    End If
            Next l
        End If
    End If
    
    Erase goto_lines

End Function

'Added to aid searching for limit lines/limit variables that have too many spaces and tabs between the delimeters
'Added on rev 1.1.2.7 @ 6/10/20
Public Function Reduce_Spaces(ByVal input_str As String, output_str As String)
    
    Dim sText As String

    sText = input_str
    
    'Convert all tabs into spaces
    While InStr(1, sText, vbTab) <> 0
        sText = Replace(sText, vbTab, " ")
    Wend
    
    'added 1.1.2.8
    If InStr(1, sText, """") = 0 And InStr(1, sText, "DLOG") = 0 Then
    
        'Reduce all multiple spaces to just a space
        While InStr(1, sText, "  ") <> 0
            sText = Replace(sText, "  ", " ")
        Wend
    
        While InStr(1, sText, "MODE ") <> 0
            sText = Replace(sText, "MODE ", "MODE")
        Wend

        While InStr(1, sText, "= ") <> 0
            sText = Replace(sText, "= ", "=")
        Wend
    
        While InStr(1, sText, " =") <> 0
            sText = Replace(sText, " =", "=")
        Wend
    
        While InStr(1, sText, " >") <> 0
            sText = Replace(sText, " >", ">")
        Wend
    
        While InStr(1, sText, " <") <> 0
            sText = Replace(sText, " <", "<")
        Wend
    
        While InStr(1, sText, "> ") <> 0
            sText = Replace(sText, "> ", ">")
        Wend
    
        While InStr(1, sText, "< ") <> 0
            sText = Replace(sText, "< ", "<")
        Wend
    
        While InStr(1, sText, "( ") <> 0
            sText = Replace(sText, "( ", "(")
        Wend
    
        While InStr(1, sText, " )") <> 0
            sText = Replace(sText, " )", ")")
        Wend
        ' end of additions on 1.1.2.8

    End If
    
    If InStr(1, sText, """") <> 0 And InStr(1, sText, "DLOG") <> 0 Then
        If InStr(1, sText, "/") < InStr(1, sText, """") And InStr(1, sText, "/") <> 0 Then
            While InStr(1, sText, "/ ") <> 0
                sText = Replace(sText, "/ ", "/")
            Wend
        
            While InStr(1, sText, " /") <> 0
                sText = Replace(sText, " /", "/")
            Wend
        End If
    End If
    
    output_str = sText

End Function

' Read all the data from the DATA array and format them as how the program reads and assign the values to limit variables
' Added on 1.1.2.8
Public Function Read_Data_Array(ByVal sText As String, line_array As Variant, x As Long)

    On Error GoTo ErrHandler
    
    Dim k As Integer, goto_number As String, str_arr() As String
    Dim d As Integer, line_num As String, direction As String
    Dim search_start As Long, search_end As Long, search_step As Integer
    Dim curr_linenum As String, i As Integer, m As Integer, str_temp As String, n As Integer
    Dim counter As Integer, item As Variant, j As Integer, index_str As String, o As Integer
    Dim first_loop_var As String, second_loop_var As String, third_loop_var As String
    Dim first_loop_var_linenum As String, second_loop_var_linenum As String, third_loop_var_linenum As String
    Dim loop1_closure_linenum As String, loop2_closure_linenum As String, loop3_closure_linenum As String
    Dim loop1_step As String, loop2_step As String, loop3_step As String, p As Integer, y As Integer, z As Integer
    Dim no_of_data_elements_per_row As Integer, step_size1 As Integer, step_size2 As Integer, step_size3 As Integer
    Dim var1_start As String, var1_end As String, data_line_num As String
    Dim var2_start As String, var2_end As String
    Dim var3_start As String, var3_end As String
    Dim index_var As String, UL_Var As String, LL_Var As String, selector_var As String, selector_var_val As Integer, temp_str As String
    
    counter = 0
    
    If InStr(1, sText, " RESTORE ") = 0 Then Exit Function
    'look for RESTORE command and read the lines it is pointed to
    Call Reduce_Spaces(sText, sText)
    Call REM_Check(sText)
    
    'get go to number
    For k = 0 To UBound(VALID_STR)
        If InStr(1, VALID_STR(k), " RESTORE ") <> 0 Then
            str_arr = Split(VALID_STR(k))
            Exit For
        End If
    Next k
    If IsVarArrayEmpty(str_arr) = False Then
        For k = 0 To UBound(str_arr)
            If str_arr(k) = "RESTORE" Then
                d = 1
            End If
            If d <> 0 And IsNumeric(str_arr(k)) = True Then
                goto_number = str_arr(k)
            End If
        Next k
        Erase str_arr
    End If
    
    If goto_number <> "" Then ' restore location found
        line_num = Get_LineNum(sText)
    End If
    
    If line_num <> "" Then
        If CLng(line_num) < CLng(goto_number) Then
            direction = "reverse"
        Else
            direction = "down"
        End If
        
        If direction = "down" Then
            search_start = LBound(line_array)
            search_end = UBound(line_array)
            search_step = 1
        ElseIf direction = "reverse" Then
            search_start = UBound(line_array)
            search_end = LBound(line_array)
            search_step = -1
        End If
        
        For k = search_start To search_end Step search_step
            curr_linenum = Trim(Get_LineNum(line_array(k)))
            If curr_linenum = goto_number Then
                For i = k To UBound(line_array)
                    Call REM_Check(line_array(i))
                    For m = 0 To UBound(VALID_STR)
                        n = InStr(1, VALID_STR(m), " DATA ")
                        If n <> 0 Then
                            str_temp = Mid(VALID_STR(m), n + 6, Len(VALID_STR(m)) - (n + 5))
                            str_arr = Split(str_temp, ",")
                            If UBound(str_arr) <> 0 Then data_line_num = Trim(Get_LineNum(VALID_STR(m)))
                            For Each item In str_arr
                                ReDim Preserve DATA_ARR(counter)
                                ReDim Preserve DATA_ARR_LineNum(counter)
                                DATA_ARR(counter) = Trim(item)
                                DATA_ARR_LineNum(counter) = data_line_num
                                counter = counter + 1
                            Next item
                            If no_of_data_elements_per_row = 0 Then no_of_data_elements_per_row = UBound(str_arr) + 1
                            Exit For
                        End If
                        If InStr(1, VALID_STR(m), " RETURN ") <> 0 Then GoTo END_DATA_SEARCH
                    Next m
                Next i
                Exit For
            End If
        Next k
    End If
END_DATA_SEARCH:

    'Read the program and determine how it assigns each value on the DATA array into the limit variable
    'using loops. Detect also the name of the limit variable
    If IsVarArrayEmpty(DATA_ARR) = False Then
    
        Debug.Print ""
        '42545    FOR I = 1 To 200
        '42550      FOR J = 1 To 2
        '42555          READ I0
        '42560          IF I0>199 THEN EXIT LOOP I GO TO 44315
        '42565          FOR K=1 TO 4 \ REM 1=WS, 2=FT, 3=QAR, 4=QT
        '42570              READ A
        '42575              IF J=1 AND K=J3 THEN Y(I0)=A \ REM LOAD HI LMT FOR THE SELECTED TEST STEP
        '42580              IF J=2 AND K=J3 THEN X(I0)=A \ REM LOAD LO LMT FOR THE SELECTED TEST STEP
        '42585          Next k
        '42590      NEXT J
        '42595    NEXT I
        '             K=0?,  K=1,   K=2,   K=3,   K=4
        '              IO,   A,     A,     A,     A
        '42635    DATA 111, 601MV ,601MV ,601MV ,601MV \ REM T201: HIGH      J=1
        '42640    DATA 111, 597MV ,597MV ,597MV ,597MV \ REM T201: LOW       J=2
        
        'Observation: 1st READ, 1st element of the array
        '             2nd READ, refers to the 2nd read already and uses a different variable
        
        'Read multiple elements:
        '3060    J=5
        '3070    FOR L=5 TO 140
        '3080    READ A \ IF A=9999 THEN L=140 \ GO TO 3150
        '3090    IF A=J THEN L=J \ J=J+5 \ READ A
        '3100    READ B,C,D,E,F
        '3110    ON I8 THEN GO TO 3120,3130,3140
        '3120    X(L)=A \ Y(L)=B \ GO TO 3150
        '3130    X(L)=C \ Y(L)=D \ GO TO 3150
        '3140    X(L)=E \ Y(L)=F
        '3150    NEXT L
        
        'detect if it's 3 nested loops
        For i = x To UBound(line_array)
            sText = Trim(line_array(i))
            Call Reduce_Spaces(sText, sText)
            REM_Check (sText)
            If first_loop_var = "" Then
                For k = 0 To UBound(VALID_STR)
                    o = InStr(1, VALID_STR(k), " FOR ")
                    m = InStr(1, VALID_STR(k), "=")
                    n = InStr(1, VALID_STR(k), " TO ")
                    p = InStr(1, VALID_STR(k), " STEP ")
                    If o <> 0 And m <> o And n <> o Then
                        If n > m And m > o Then 'for loop beginning found
                            'get the variable
                            first_loop_var = Trim(Mid(VALID_STR(k), o + 5, m - (o + 5)))
                            first_loop_var_linenum = Get_LineNum(sText)
                            var1_start = Trim(Mid(VALID_STR(k), m + 1, n - m))
                            If p <> 0 Then
                                var1_end = Trim(Mid(VALID_STR(k), n + 4, p - (n + 4)))
                                loop1_step = Trim(Mid(VALID_STR(k), p + 6, Len(VALID_STR(k)) - (p + 5)))
                            Else
                                var1_end = Trim(Mid(VALID_STR(k), n + 4, Len(VALID_STR(k)) - (n + 3)))
                                loop1_step = "0"
                            End If
                            GoTo NEXT_LINE
                        End If
                    End If
                Next k '
            End If
            If first_loop_var <> "" And second_loop_var = "" Then
                For k = 0 To UBound(VALID_STR)
                    o = InStr(1, VALID_STR(k), " FOR ")
                    m = InStr(1, VALID_STR(k), "=")
                    n = InStr(1, VALID_STR(k), " TO ")
                    p = InStr(1, VALID_STR(k), " STEP ")
                    If o <> 0 And m <> o And n <> o Then
                        If n > m And m > o Then 'for loop beginning found
                            'get the variable
                            second_loop_var = Trim(Mid(VALID_STR(k), o + 5, m - (o + 5)))
                            second_loop_var_linenum = Get_LineNum(sText)
                            var2_start = Trim(Mid(VALID_STR(k), m + 1, n - m))
                            If p <> 0 Then
                                var2_end = Trim(Mid(VALID_STR(k), n + 4, p - (n + 4)))
                                loop2_step = Trim(Mid(VALID_STR(k), p + 6, Len(VALID_STR(k)) - (p + 5)))
                            Else
                                var2_end = Trim(Mid(VALID_STR(k), n + 4, Len(VALID_STR(k)) - (n + 3)))
                                loop2_step = "0"
                            End If
                            GoTo NEXT_LINE
                        End If
                    End If
                Next k
            End If
            If first_loop_var <> "" And second_loop_var <> "" And third_loop_var = "" Then
                For k = 0 To UBound(VALID_STR)
                    o = InStr(1, VALID_STR(k), " FOR ")
                    m = InStr(1, VALID_STR(k), "=")
                    n = InStr(1, VALID_STR(k), " TO ")
                    p = InStr(1, VALID_STR(k), " STEP ")
                    If o <> 0 And m <> o And n <> o Then
                        If n > m And m > o Then 'for loop beginning found
                            'get the variable
                            third_loop_var = Trim(Mid(VALID_STR(k), o + 5, m - (o + 5)))
                            third_loop_var_linenum = Get_LineNum(sText)
                            var3_start = Trim(Mid(VALID_STR(k), m + 1, n - m))
                            If p <> 0 Then
                                loop3_step = Trim(Mid(VALID_STR(k), p + 6, Len(VALID_STR(k)) - (p + 5)))
                                var3_end = Trim(Mid(VALID_STR(k), n + 4, p - (n + 4)))
                            Else
                                var3_end = Trim(Mid(VALID_STR(k), n + 4, Len(VALID_STR(k)) - (n + 3)))
                                loop3_step = "0"
                            End If
                            GoTo NEXT_LINE
                        End If
                    End If
                Next k
            End If
            For k = 0 To UBound(VALID_STR)
                If third_loop_var <> "" Then
                    o = InStr(1, VALID_STR(k), "NEXT " & third_loop_var)
                    If o <> 0 Then
                        loop3_closure_linenum = Get_LineNum(sText)
                        GoTo NEXT_VALID_STR
                    End If
                End If
                If second_loop_var <> "" Then
                    o = InStr(1, VALID_STR(k), "NEXT " & second_loop_var)
                    If o <> 0 Then
                        loop2_closure_linenum = Get_LineNum(sText)
                        GoTo NEXT_VALID_STR
                    End If
                End If
                If first_loop_var <> "" Then
                    o = InStr(1, VALID_STR(k), "NEXT " & first_loop_var)
                    If o <> 0 Then
                        loop1_closure_linenum = Get_LineNum(sText)
                        GoTo EXIT_LOOP_SEARCH
                    End If
                End If
NEXT_VALID_STR:
            Next k
            
            'Detect index_var - READ I0
            If index_var = "" Then
                For k = 0 To UBound(VALID_STR)
                    o = InStr(1, VALID_STR(k), " READ ")
                    If o <> 0 Then
                        index_var = Trim(Mid(VALID_STR(k), o + 6, Len(VALID_STR(k)) - o + 6))
                    End If
                Next k
            End If
            
            If index_var <> "" Then
                'look for string containing the index var
                For k = 0 To UBound(VALID_STR)
                    m = InStr(1, VALID_STR(k), "(" & index_var & ")")
                    n = InStr(1, VALID_STR(k), second_loop_var & "=" & var2_start)
                    o = InStr(1, VALID_STR(k), second_loop_var & "=" & var2_end)
                    p = InStr(1, VALID_STR(k), " THEN ")
                    If m <> 0 And n <> 0 And p <> 0 Then
                        UL_Var = Trim(Mid(VALID_STR(k), p + 6, m - (p + 6)))
                    ElseIf m <> 0 And o <> 0 And p <> 0 Then
                        LL_Var = Trim(Mid(VALID_STR(k), p + 6, m - (p + 6)))
                    End If
                Next k
            End If
            
            'Get the selector variable
            'IF J=1 AND K=J3 THEN Y(I0)=A
            If UL_Var <> "" And LL_Var <> "" And selector_var = "" Then
                For k = 0 To UBound(VALID_STR)
                    m = InStr(1, VALID_STR(k), "(" & index_var & ")")
                    n = InStr(1, VALID_STR(k), third_loop_var & "=")
                    'o = InStr(1, VALID_STR(k), third_loop_var & "=")
                    p = InStr(1, VALID_STR(k), " THEN ")
                    y = InStr(1, VALID_STR(k), UL_Var & "(")
                    z = InStr(1, VALID_STR(k), LL_Var & "(")
                    If n <> 0 And p <> 0 And (z <> 0 Or y <> 0) Then
                        selector_var = Trim(Mid(VALID_STR(k), n + Len(third_loop_var) + 1, p - (n + Len(third_loop_var) + 1)))
                        Exit For
                    End If
                Next k
            End If
                        
            If first_loop_var <> "" And second_loop_var <> "" And third_loop_var <> "" _
                And selector_var <> "" And var2_end <> "" And no_of_data_elements_per_row <> 0 Then GoTo EXIT_LOOP_SEARCH
NEXT_LINE:
        Next i
EXIT_LOOP_SEARCH:

        'get the value of the selector_var
        If selector_var <> "" Then
            For i = 0 To UBound(line_array)
                sText = Trim(line_array(i))
                Call Reduce_Spaces(sText, sText)
                REM_Check (sText)
                For k = 0 To UBound(VALID_STR)
                    'VALID_STR(k) = "370    J3=MODE3"
                    If InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 Then
                        If InStr(1, VALID_STR(k), selector_var & "=") > 0 Then
                            temp_str = Trim(Mid(VALID_STR(k), InStr(1, VALID_STR(k), "=") + 1, Len(VALID_STR(k)) - (InStr(1, VALID_STR(k), "="))))
                            If IsNumeric(temp_str) Then
                                selector_var_val = CInt(temp_str)
                                Exit For
                            Else
                                selector_var_val = -1
                                o = i
                                Exit For
                            End If
                        End If
                    End If
                Next k
            Next i
        End If
        
        'get the value of the new selector_var if previous pointed to another variable
        If selector_var_val = -1 Then
            For i = o To LBound(line_array) Step -1
                sText = Trim(line_array(i))
                Call Reduce_Spaces(sText, sText)
                REM_Check (sText)
                For k = 0 To UBound(VALID_STR)
                    If InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 Then
                        If InStr(1, VALID_STR(k), temp_str & "=") > 0 Then
                            temp_str = Trim(Mid(VALID_STR(k), InStr(1, VALID_STR(k), "=") + 1, Len(VALID_STR(k)) - (InStr(1, VALID_STR(k), "="))))
                            If IsNumeric(temp_str) Then
                                selector_var_val = CInt(temp_str)
                                Exit For
                            Else
                                selector_var_val = 1
                                Exit For
                            End If
                        End If
                    End If
                Next k
            Next i
        End If
       
        'Parse the Data array based on three nested loops
        'working for 3773
        If first_loop_var <> "" And second_loop_var <> "" And third_loop_var <> "" Then
            counter = 0
            If IsNumeric(var2_end) And CInt(var2_end) <> 0 Then step_size2 = CInt(var2_end) Else step_size2 = 2
            If IsNumeric(var3_end) And CInt(var3_end) <> 0 Then step_size3 = CInt(var3_end) Else step_size3 = no_of_data_elements_per_row
            For i = 0 To UBound(DATA_ARR) Step step_size2 'FOR J = 1 To 2
                For j = 0 To step_size2 - 1
                    For k = 1 To step_size3
                        If j = 0 And k = selector_var_val And ((i + j) * no_of_data_elements_per_row) + k < UBound(DATA_ARR) Then
                            index_str = DATA_ARR((i + j) * no_of_data_elements_per_row)
                            ReDim Preserve Limit_Array(counter)
                            Limit_Array(counter) = DATA_ARR_LineNum((i + j) * no_of_data_elements_per_row + k) & " " & UL_Var & "(" & index_str & ")=" & DATA_ARR((i + j) * no_of_data_elements_per_row + k)
                            counter = counter + 1
                        End If
                        If j = 1 And k = selector_var_val And ((i + j) * no_of_data_elements_per_row) + k < UBound(DATA_ARR) Then
                            index_str = DATA_ARR((i + j) * no_of_data_elements_per_row)
                            ReDim Preserve Limit_Array(counter)
                            Limit_Array(counter) = DATA_ARR_LineNum((i + j) * no_of_data_elements_per_row + k) & " " & LL_Var & "(" & index_str & ")=" & DATA_ARR((i + j) * no_of_data_elements_per_row + k)
                            counter = counter + 1
                        End If
                    Next k
                Next j
            Next i
        End If
        
    End If 'if data_arr is not empty
    
ErrHandler:

    'Erase line_array

End Function

Public Function Load_Vars_with_TNUMs(ByVal sText As String, line_array As Variant, x As Long)

    On Error GoTo ErrHandler

    'Example:
    '2320 TEST # 100, "CONTINUITY [F] G-F/S" \ B(TNUM )=-1.2V \ T(TNUM )=-0.8V
    Dim l As Integer, m As Integer, n As Integer, o As Integer, k As Integer, p As Integer
    Dim current_line As String, i As Long, temp_str As String, counter As Integer, j As Integer
    Dim tnum As String
    
    counter = 0
    Call Reduce_Spaces(sText, sText)
    REM_Check (sText)
    current_line = Get_LineNum(sText)
    For k = 0 To UBound(VALID_STR)
        m = InStr(1, VALID_STR(k), " TEST # ")
        l = Len(" TEST # ")
        n = InStr(1, VALID_STR(k), ", ")
        o = InStr(1, VALID_STR(k), """")
        If o <> 0 Then p = InStr(o + 1, VALID_STR(k), """")
        j = InStr(1, VALID_STR(k), "=")
        
        If m <> 0 And n <> 0 And o <> 0 And p <> 0 Then
            If o < p Then ' TNUM and TNAME initialization found
                'get the tnum
                tnum = Trim(Mid(VALID_STR(k), m + l, n - (m + l)))
            End If
        End If
        If IsNumeric(tnum) And InStr(1, VALID_STR(k), "TNUM") <> 0 And j <> 0 Then
            temp_str = Replace(VALID_STR(k), "TNUM", tnum)
            If IsVarArrayEmpty(Limit_Array) = False Then
                counter = UBound(Limit_Array) + 1
                ReDim Preserve Limit_Array(counter)
                Limit_Array(counter) = current_line & "  " & temp_str
            Else
                ReDim Preserve Limit_Array(counter)
                Limit_Array(counter) = current_line & "  " & temp_str
                counter = counter + 1
            End If
        End If
    Next k
'    If temp_str = "" Then
'        For i = x + 1 To UBound(line_array)
'            sText = line_array(i)
'            current_line = Get_LineNum(sText)
'            Call Reduce_Spaces(sText, sText)
'            REM_Check (sText)
'            For k = 0 To UBound(VALID_STR)
'                m = InStr(1, VALID_STR(k), " TEST # ")
'                n = InStr(1, VALID_STR(k), "=")
'                o = InStr(1, VALID_STR(k), "(")
'                p = InStr(1, VALID_STR(k), ")")
'
'                If m <> 0 Then GoTo EXIT_SEARCH
'
'                If n <> 0 And o <> 0 And p <> 0 And InStr(1, VALID_STR(k), "TNUM") <> 0 Then
'                    temp_str = Replace(VALID_STR(k), "TNUM", tnum)
'                    If IsVarArrayEmpty(Limit_Array) = False Then
'                        counter = UBound(Limit_Array) + 1
'                        ReDim Preserve Limit_Array(counter)
'                        Limit_Array(counter) = current_line & "  " & temp_str
'                    Else
'                        ReDim Preserve Limit_Array(counter)
'                        Limit_Array(counter) = current_line & "  " & temp_str
'                        counter = counter + 1
'                    End If
'                End If
'            Next k
'        Next i
'    End If
    
'EXIT_SEARCH:
ErrHandler:

End Function
'Added on 7/3/20 for version 1.1.3.4
'Some great TE's dlog a different variable than the one being compared to the limits even though they have the same value.
'Example:
        '  2165    A=C(1)
        '  2170    IF C(1)<-8.3V OR C(1)>-6.2V THEN FAIL
        '  2180    DLOG A V 5.3 "CONT ADJ TO GND"
'  negated sample:
'  2610    IF -C<B(TNUM ) OR -C>T(TNUM ) THEN FAIL \ DISQ BINS 1-16,17-30
'  2620    DLOG C MA 5.2 "-IS [F] @ +/-5V"
Public Function Search_For_2nd_Var2dlog(ByVal line_array As Variant, ByVal index As Long)

    On Error GoTo ExitFunction
    Dim i As Long, x As Integer, k As Integer, q As Integer, lim_line_number As String
    Dim var2dlog As String, search_line As String, s As Integer, fail_flag As Boolean
    Dim var2dlog_2 As String, mode_keys As Variant, key As Variant, IS_MODE As Boolean
    Dim sText As String, goto_flag As Integer, d As Integer, v As Integer, su As Integer
    Dim tu As Integer, si As Integer, ti As Integer, lim_flag As Integer, y As Integer, z As Integer
    Dim LIM_LINE_ARR1() As Variant, search_termination As Integer
    
    NEGATED_LIMITS = False
    VAR2DLOG_ORIG = VAR2DLOG_COMMENT
    var2dlog = VAR2DLOG_COMMENT
    var2dlog_2 = ""
    q = 0
    search_termination = 0 '1.1.7.2
    
    If var2dlog <> "" Then
        For i = index To LBound(line_array) Step -1
            sText = Trim(line_array(i))
            Call Reduce_Spaces(sText, sText)
            'look for var2dlog=
            REM_Check (sText)
            
            For k = 0 To UBound(VALID_STR)
                q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                x = InStr(1, VALID_STR(k), var2dlog & "=")
                If x <> 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 And InStr(1, VALID_STR(k), "DLOG") = 0 Then
                    var2dlog_2 = Mid(VALID_STR(k), x + Len(var2dlog) + 1, Len(VALID_STR(k)) - (x + Len(var2dlog)))
                    If InStr(1, var2dlog_2, "-") = 1 Then ' added on 1.1.3.5
                        If var2dlog_2 = "-" & var2dlog Then NEGATED_LIMITS = True
                        If var2dlog_2 = "-(" & var2dlog & ")" Then NEGATED_LIMITS = True
                    End If
                End If
                If q > 0 Then GoTo EXIT_SEARCH_1
            Next k
        Next i
        
EXIT_SEARCH_1:
        '1.1.5.1 - if the equation is the reverse, i.e. C(1)=A, but C(1) is being compared to limits while A is datalogged.
        If var2dlog_2 = "" Then
            search_termination = search_termination + 1
            q = 0
            For i = index To LBound(line_array) Step -1
                sText = Trim(line_array(i))
                Call Reduce_Spaces(sText, sText)
                'look for "=var2dlog"
                REM_Check (sText)
                
                For k = 0 To UBound(VALID_STR)
                    q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                    x = InStr(1, VALID_STR(k), "=" & var2dlog)
                    z = InStr(1, VALID_STR(k), "=-" & var2dlog) + InStr(1, VALID_STR(k), "=-(" & var2dlog & ")")
                    If x <> 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 And InStr(1, VALID_STR(k), "DLOG") = 0 Then
                        If (x + Len(var2dlog)) - Len(VALID_STR(k)) = 0 Then
                            var2dlog_2 = Trim(Mid(VALID_STR(k), 1, x - 1))
                            'remove the line number
                            y = InStr(1, var2dlog_2, " ") ' 1st occurence of space after line number
                            If y <> 0 Then var2dlog_2 = Trim(Mid(var2dlog_2, y + 1, Len(var2dlog_2) - y))
                        End If
                    ElseIf z <> 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 And InStr(1, VALID_STR(k), "DLOG") = 0 Then
                        If (z + 1 + Len(var2dlog)) - Len(VALID_STR(k)) = 0 Then
                            var2dlog_2 = Trim(Mid(VALID_STR(k), 1, z - 1))
                            'remove the line number
                            y = InStr(1, var2dlog_2, " ") ' 1st occurence of space after line number
                            If y <> 0 Then var2dlog_2 = Trim(Mid(var2dlog_2, y + 1, Len(var2dlog_2) - y))
                            NEGATED_LIMITS = True
                        End If
                    End If
                    If q > 0 Then GoTo EXIT_SEARCH_2
                Next k
            Next i
        End If
        'end of 1.1.5.1 addition
        
EXIT_SEARCH_2:
        'try again with a negated var2dlog
        If var2dlog_2 = "" Then
            var2dlog_2 = "-" & var2dlog
            NEGATED_LIMITS = True
        End If
    End If

    'Search for the limit line using the 2nd var2dlog
    If var2dlog_2 <> "" Then
    
        var2dlog = var2dlog_2
        VAR2DLOG_COMMENT = var2dlog_2
    
        q = 0
        x = index
    
        For i = x - 1 To LBound(line_array) Step -1
            search_line = Trim(line_array(i))

            If search_line <> "" Then Call Reduce_Spaces(search_line, search_line)
            
            lim_line_number = Trim(Get_LineNum(search_line))
            
            REM_Check (search_line)
                           
            For k = 0 To UBound(VALID_STR)
            
                '1.1.0.9
                IN_BETWEEN_LINES = False
            
                Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
                
                If VALID_STR(k) <> "" Then
                
                    '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                    If InStr(1, line_array(i - 1), " GO TO ") <> 0 And CONDITIONAL_DLOG = False _
                        And InStr(1, VALID_STR(k), "DLOG " & var2dlog) <> 0 Then CONDITIONAL_DLOG = True
                    If CONDITIONAL_DLOG = False Then q = q + InStr(1, VALID_STR(k), "DLOG " & var2dlog & " ") '1.1.2.7
                    'terminate as well if var2dlog came from an equation
                    If InStr(1, VALID_STR(k), var2dlog & "=") > 0 And InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 Then q = q + 1
                    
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
                    s = InStr(1, line_array(x - 1), key)
                    If s > 0 And InStr(1, line_array(x - 1), " THEN ") = 0 And InStr(1, line_array(x - 1), " IF ") = 0 Then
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
                        (InStr(1, VALID_STR(k), Trim(Get_LineNum(line_array(x - 1)))) > 0 _
                        And x > 1 And InStr(1, line_array(x - 1), " REM") > 0 _
                        And (InStr(1, line_array(x - 1), " FAIL") = 0 And InStr(1, line_array(x - 1), " GO TO") = 0)) Or IN_BETWEEN_LINES = True Then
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
                            (InStr(1, VALID_STR(k), Trim(Get_LineNum(line_array(x - 1)))) > 0 _
                            And x > 1 And InStr(1, line_array(x - 1), " REM") > 0 _
                            And InStr(1, line_array(x - 1), " FAIL") = 0 And (InStr(1, line_array(x - 1), " GO TO") = 0 _
                            Or InStr(1, line_array(x - 1), " THEN GO TO ") > 0)) Then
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
            'exit when "TEST #" string is found
            If q > 0 Then Exit For
        Next i
EXIT_LOOP:
    End If
    
    '1.1.7.2 - try one more search using the reverse of the var2dlog equation
    If search_termination = 0 And LIM_INDEX = 0 And LIM_LINE = "" And VAR2DLOG_ORIG <> "" Then
        var2dlog_2 = "" 'reset if ever there's a previous assignment
        var2dlog = VAR2DLOG_ORIG 'change back instead of the previous var2dlog_2
       GoTo EXIT_SEARCH_1
    End If
    
ExitFunction:

    '1.0.8.7 - modified so to avoid error when index > 0 but actual array is empty
    If LIM_INDEX <> 0 And IsVarArrayEmpty(LIM_LINE_ARR1) = False Then
        LIM_LINE_ARR2 = RemoveDupesColl(LIM_LINE_ARR1)
    Else
        LIM_INDEX = 0
    End If
       
    If IsVarArrayEmpty(LIM_LINE_ARR1) = False Then Erase LIM_LINE_ARR1

End Function

'Check if string has variables

Public Function Check_Lines4Vars(ByVal strline As Variant) As Boolean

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
                
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = v
                    arr_x = arr_x + 1
            
                '           A16(12)                     A1(100)                 S(22,1)                     S(2,11)                     X(1234)
                ElseIf m Like "[A-Za-z]##(##)" Or m Like "[A-Za-z]#(###)" Or m Like "[A-Z](##,#)" Or m Like "[A-Z](#,##)" Or m Like "[A-Z](####)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = m
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
            
                '           A16(1)                          A6(10)                      A(100)                  S(2,1)
                ElseIf o Like "[A-Za-z]#([0-9])" Or o Like "[A-Za-z]#(##)" Or o Like "[A-Za-z](###)" Or o Like "[A-Z](#,#)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = o
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
    
                '           A(1)                        A(12)                      A1                   A12                 A6(1)
                ElseIf j Like "[A-Za-z]([0-9])" Or j Like "[A-Za-z](##)" Or j Like "[A-Za-z]#" Or j Like "[A-Za-z]##" Or j Like "[A-Za-z]#(#)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = j
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                
                '                 A(1)                        A(12)                      A1                   A12
                ElseIf y Like "[A-Za-z]([0-9])" Or y Like "[A-Za-z](##)" Or y Like "[A-Za-z]#" Or y Like "[A-Za-z]##" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = y
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                     
                '1.0.4.7
                ElseIf w Like "([A-Z]/" Or w Like "([A-Z][*]" Or w Like "([A-Z]-" Or w Like "([A-Z]+" Or w Like "+[A-Z])" _
                    Or w Like "-[A-Z])" Or w Like "[*][A-Z])" Or w Like "/[A-Z])" Or w Like "+[A-Z]+" Or w Like "+[A-Z]-" _
                    Or w Like "+[A-Z]/" Or w Like "+[A-Z][*]" Or w Like "-[A-Z]+" Or w Like "-[A-Z]-" Or w Like "-[A-Z][*]" _
                    Or w Like "-[A-Z]/" Or w Like "[*][A-Z]+" Or w Like "[*][A-Z]-" Or w Like "[*][A-Z]/" Or w Like "[*][A-Z][*]" _
                    Or w Like "/[A-Z]+" Or w Like "/[A-Z]-" Or w Like "/[A-Z]/" Or w Like "/[A-Z][*]" Or w Like "([A-Z])" Then
                    
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = Mid(w, 2, 1)
                    arr_x = arr_x + 1
                
                '               A(1)                        A(12)                      A1                   A12
                ElseIf k Like "[A-Za-z]([0-9])" Or k Like "[A-Za-z](##)" Or k Like "[A-Za-z]#" Or k Like "[A-Za-z]##" Then
                    'ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    'Lim_Vars(arr_x) = k
                    arr_x = arr_x + 1
                End If
            
            Next h
            
            'added 1.0.1.1 - support for single letter lim var, limited to single character strline (e.g. T)
            If Len(strline) = 1 And strline Like "[A-Za-z]" Then
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = strline
                arr_x = arr_x + 1
            End If
            
            'added 1.0.2.4 - support for single letter lim var, limited to single character strline (e.g. -S)
            If Len(strline) = 2 And strline Like "-[A-Za-z]" Then
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = Replace(strline, "-", "")
                arr_x = arr_x + 1
            End If
            
            ' if limit is like 'T+E' or 'T/E' or 'T*E' or 'T-E'
            If Len(strline) = 3 And (strline Like "[A-Z]+[A-Z]" Or strline Like "[A-Z]-[A-Z]" Or strline Like "[A-Z]/[A-Z]" _
                Or strline Like "[A-Z][*][A-Z]") Then
                'get the 1st Letter
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = Mid(strline, 1, 1)
                arr_x = arr_x + 1

                'get the 2nd Letter
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = Mid(strline, 3, 1)
                arr_x = arr_x + 1
            End If '1.0.1.1
            
            ' if limit is like '(T+E)' or '(T/E)' or '(T*E)' or '(T-E)'
            If Len(strline) = 5 And (strline Like "([A-Z]+[A-Z])" Or strline Like "([A-Z]-[A-Z])" Or strline Like "([A-Z]/[A-Z])" _
                Or strline Like "[A-Z][*][A-Z]") Then
                'get the 1st Letter
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = Mid(strline, 2, 1)
                arr_x = arr_x + 1
                
                'get the 2nd Letter
                'ReDim Preserve Lim_Vars(arr_x)
                'Lim_Vars(arr_x) = Mid(strline, 4, 1)
                'arr_x = arr_x + 1
            End If '1.0.1.1
            
            u = Mid(strline, 1, 2)
            If u Like "[A-Z]+" Or u Like "[A-Z]-" Or u Like "[A-Z][*]" Or u Like "[A-Z]/" Then
                'get the only Letter
                p = Mid(strline, 1, 1)
                If p <> "V" And p <> "A" And p <> "S" Then
                    'ReDim Preserve Lim_Vars(arr_x)
                    'Lim_Vars(arr_x) = p
                    arr_x = arr_x + 1
                End If
            End If
            
            'if limit like 1-B
            If Len(strline) >= 3 Then
                u = Mid(strline, Len(strline) - 1, 2)
                If u Like "+[A-Z]" Or u Like "-[A-Z]" Or u Like "[*][A-Z]" Then 'Or u Like "/[A-Z]" Then
                    p = Mid(strline, Len(strline), 1)
                    If p <> "V" And p <> "A" And p <> "S" Then
                        'ReDim Preserve Lim_Vars(arr_x)
                        'Lim_Vars(arr_x) = p
                        arr_x = arr_x + 1
                    End If
                End If
            End If
            
        End If
        
        If arr_x <> 0 Then
            Check_Lines4Vars = True
        Else
            Check_Lines4Vars = False
        End If
    
End Function

'Added on 1.1.4.0 - Mark lines being jumped by go to
Public Function Mark_Jumped_Lines(ByVal current_line As String, ByVal line_array As Variant)
    
    On Error GoTo ExitFunction
    
    Dim i As Long, k As Integer, goto_line As String, Line As Variant, temp_str As String
    Dim linenum As String, j As Long, curr_linenum As String
    
    If IsNumeric(current_line) Then
        
        For i = LAST_LINE_SEARCHED To UBound(line_array)
        
            Line = Trim(line_array(i))
            Call Reduce_Spaces(Line, temp_str)
'            REM_Check (temp_str)
'            For k = 0 To UBound(VALID_STR) 'ensuring that the line contains valid string
                linenum = Trim(Get_LineNum(temp_str))
                DoEvents
                If linenum = current_line Then 'start the search
                    For j = i To UBound(line_array)
                        Line = Trim(line_array(j))
                        Call Reduce_Spaces(Line, temp_str)
                        REM_Check (temp_str)
                        For k = 0 To UBound(VALID_STR)
                            Call Mode_Filter(VALID_STR(k), VALID_STR(k))
                            If InStr(1, VALID_STR(k), " GO TO ") <> 0 And InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 And InStr(1, VALID_STR(k), " ON STOP ") = 0 Then
                                Call get_goto_line(VALID_STR(k), goto_line)
                                curr_linenum = Trim(Get_LineNum(line_array(j)))
                                If IsNumeric(goto_line) And IsNumeric(curr_linenum) Then
                                    Call mark_filtered_modes(curr_linenum, line_array, goto_line)
                                    GoTo EXIT_LOOP
                                End If
                            End If
                            
                            If (InStr(1, VALID_STR(k), " DLOG ") <> 0 And InStr(1, VALID_STR(k), """") <> 0 And InStr(1, VALID_STR(k), ".") <> 0) Or _
                                InStr(1, VALID_STR(k), " TEST # ") <> 0 Then
                                    GoTo EXIT_LOOP
                            End If
                        Next k
                        
                    Next j
                End If
'            Next k
        Next i
    
    End If
EXIT_LOOP:
    LAST_LINE_SEARCHED = i
ExitFunction:

End Function

Public Function Remarks_Cleaner(ByVal strline As String) As String

    Dim linenum As String, str_arr() As String, x As Integer, i As Integer, temp_str As String
    
    linenum = Trim(Get_LineNum(strline))
    strline = Trim(strline) ' remove and leading spaces
    Call Reduce_Spaces(strline, strline)
    
    temp_str = ""
    
    REM_Check (strline)
    For x = 0 To UBound(VALID_STR)
        If VALID_STR(x) <> "" Then
            If InStr(1, VALID_STR(x), linenum & " ") = 0 Then
                If x = 0 Then
                    temp_str = linenum & " " & VALID_STR(x)
                Else
                    temp_str = temp_str & " \ " & VALID_STR(x)
                End If
            ElseIf InStr(1, VALID_STR(x), linenum & " ") = 1 Then
                If x = 0 Then
                    temp_str = VALID_STR(x)
                Else
                    temp_str = temp_str & " \ " & VALID_STR(x)
                End If
            End If
        End If
    Next x
    
    Remarks_Cleaner = temp_str
    
End Function

Public Function Load_Subs(ByVal strline As String, ByVal line_array As Variant)

    On Error GoTo EXIT_SEARCH
    Dim go_sub_line As String, sText As String, i As Long, k As Integer, temp_str As String, j As Long
    Dim current_line As String, start_loading As Boolean, index As Long, marked As String, m As Integer
    Dim linenum As String
    
    start_loading = False
    
    strline = Remarks_Cleaner(strline)
    
    If strline <> "" Then
        Call get_goto_line(strline, go_sub_line)
        If IsVarArrayEmpty(LOADED_SUBS) = True Then
            index = 0
        Else
            index = UBound(LOADED_SUBS)
        End If
        
        For i = 0 To UBound(line_array)
            sText = Trim(line_array(i))
            Call Reduce_Spaces(sText, sText)
            current_line = Trim(Get_LineNum(sText))
            
            'Skip line when linenum is marked/filtered line number - 1.1.4.0
            If LINE_SKIP = True Then
                marked = current_line
                If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                    For j = 0 To UBound(FILTERED_TNUMS)
                        If marked <> "" Then
                            If FILTERED_TNUMS(j) = marked Then
                                'Skip
                                GoTo NEXT_LINE
                            End If
                        End If
                    Next j
                End If
            End If
            
            If IsNumeric(go_sub_line) And IsNumeric(current_line) Then
                If go_sub_line = current_line Then start_loading = True
            End If
            If start_loading = True Then
                ReDim Preserve LOADED_SUBS(index)
                temp_str = Remarks_Cleaner(line_array(i))
                linenum = Trim(Get_LineNum(temp_str))
                REM_Check (temp_str)
                For m = 0 To UBound(VALID_STR)
                    If VALID_STR(m) <> "" Then
                        If IsVarArrayEmpty(LOADED_SUBS) = False Then index = index + 1
                        ReDim Preserve LOADED_SUBS(index)
                        If m > 0 Then
                            LOADED_SUBS(index) = linenum & " " & VALID_STR(m)
                        Else
                            LOADED_SUBS(index) = VALID_STR(m)
                        End If
                        If IsVarArrayEmpty(LOADED_SUBS) = True Then index = index + 1
                    End If
                Next m
            End If
            REM_Check (sText)
            For k = 0 To UBound(VALID_STR)
                If InStr(1, VALID_STR(k), "RETURN") > 0 And InStr(1, VALID_STR(k), """") = 0 And start_loading = True Then
                    GoTo EXIT_SEARCH
                End If
            Next k
NEXT_LINE:
        Next i
    End If
    
EXIT_SEARCH:

Erase line_array

End Function

Public Function Clear_All_Arrays()
        
        On Error Resume Next
        Dim i As Integer

        If IsVarArrayEmpty(LINENUM_COLLECTOR) = False Then
             Erase LINENUM_COLLECTOR
        End If
              
        If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
            Erase FILTERED_TNUMS
        End If
              
        For i = 0 To UBound(LIMITS_DATA_ARR)
            LIMITS_DATA_ARR(i, 0) = ""
            LIMITS_DATA_ARR(i, 1) = ""
            LIMITS_DATA_ARR(i, 2) = ""
        Next i
        
        LIM_LINE = ""
        DLOG_LINE = ""

        If IsVarArrayEmpty(DLOG_LINE_ARR) = False Then Erase DLOG_LINE_ARR '1.1.2.7
        DLOG_INDEX = 0 '1.1.2.7
        If IsVarArrayEmpty(SUB_LINES) = False Then Erase SUB_LINES
        If IsVarArrayEmpty(Limit_Array) = False Then Erase Limit_Array
        If IsVarArrayEmpty(DATA_ARR) = False Then Erase DATA_ARR
        If IsVarArrayEmpty(DATA_ARR_LineNum) = False Then Erase DATA_ARR_LineNum
        If IsVarArrayEmpty(LOADED_SUBS) = False Then Erase LOADED_SUBS
        
        LAST_LINE_SEARCHED = 0
        LINE_SKIP = False

End Function
