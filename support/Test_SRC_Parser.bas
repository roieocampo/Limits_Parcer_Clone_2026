Attribute VB_Name = "Test_SRC_Parser"
Option Explicit

'Public TEST_LIST() As String 'already declared in parse with ref sequencer
Public TEST_LIST_TNUM() As String
Public TEST_LIST_UNIT() As String
'get the test list from stdf file - 1.1.1.5
Public Function Parse_STDF()

' From my Cal to STDF converter
'    'Write binary data
'    bw.Write (REC_LEN) - Unit16
'    bw.Write (REC_TYP)
'    bw.Write (REC_SUB)
'    bw.Write (TEST_NUM)
'    bw.Write (HEAD_NUM)
'    bw.Write (SITE_NUM)
'    bw.Write (TEST_FLG)
'    bw.Write (PARM_FLG)
'    bw.Write (result)
'
'    If TEST_TXT <> "" Then
'        bw.Write (TEST_TXT)
'    Else
'        bw.Write (Dummy_Byte)
'    End If
'
'    bw.Write (Dummy_Byte) 'ALARM_ID
'    bw.Write (OPT_FLAG)
'    bw.Write (RES_SCAL)
'    bw.Write (LLM_SCAL)
'    bw.Write (HLM_SCAL)
'    bw.Write (LO_LIMIT)
'    bw.Write (HI_LIMIT)
'    'If i = 0 Then
'    'If Tunit_Len > 1 Then
'    If UNITS <> "" Then
'        bw.Write (UNITS)
'    Else
'        bw.Write (Dummy_Byte)
'    End If

    On Error GoTo ErrorHandler

    Dim byteArr() As Byte
    Dim fileInt As Integer: fileInt = FreeFile
    Dim FilePath As String
    Dim i As Long, j As Long, x As Long
    Dim counter As Integer
    Dim PTR_found As Boolean
    Dim tname_temp As String
    Dim PTR_Len As Long
    Dim Tname_Len As Integer
    Dim Tunit_Len As Integer
    Dim offset As Integer
    Dim temp_str As String
    
    Erase TEST_LIST 'clear prior start
    Erase TEST_LIST_TNUM
    Erase TEST_LIST_UNIT
    
    counter = 0
    tname_temp = ""
    PTR_found = False
    
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\ETS Cal Log to STDF Converter\07E364T4_Cal_ETS-007_10072019_MCU.STDF"
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\Desktop\Debbie\EQT3045.02_LT3045HMSE#PBF-ES_L923820.1_S0_T_PRI_ST13_HD2_012319_183349.STDF"
    FilePath = references.stdf_path.value
    
    Open FilePath For Binary Access Read As #fileInt
    ReDim byteArr(0 To LOF(fileInt) - 1)
    Get #fileInt, , byteArr
    Close #fileInt
    
    For i = 0 To UBound(byteArr)
        If i < UBound(byteArr) Then
            If byteArr(i) = 15 And byteArr(i + 1) = 10 And i > 2 Then
                PTR_found = True
                'Get the stream length
                If byteArr(1) = 0 And byteArr(0) <> 0 Then 'STDF from DLOG has bytes reversed vs. STDF saved from Datatool
                    PTR_Len = byteArr(i - 2) + byteArr(i - 1) * 256
                Else
                    PTR_Len = byteArr(i - 1) + byteArr(i - 2) * 256
                End If
                
                'detect if previous test number is already extracted and its corresponding tname is blank, for loop exit
                If IsVarArrayEmpty(TEST_LIST_TNUM) = False Then
                    If byteArr(1) = 0 And byteArr(0) <> 0 Then
                        temp_str = CStr(byteArr(i + 2) + byteArr(i + 2 + 1) * 2 ^ 8 + byteArr(i + 2 + 2) * 2 ^ 16 + byteArr(i + 2 + 3) * 2 ^ 24)
                    Else
                        temp_str = CStr(byteArr(i + 2 + 3) + byteArr(i + 2 + 2) * 2 ^ 8 + byteArr(i + 2 + 1) * 2 ^ 16 + byteArr(i + 2) * 2 ^ 24)
                    End If
                    
                    For j = 0 To UBound(TEST_LIST_TNUM)
                        If TEST_LIST_TNUM(j) <> "" And j <> counter Then
                            If TEST_LIST_TNUM(j) = temp_str Then
                                i = i + PTR_Len + 2 ' 2 is the record lenth bytes of the previous PTR
                                GoTo BypassRecord
                            End If
                        End If
                    Next j
                End If
                
                'TNUM is U*4/UInt32 meaning 4bytes, 1 bit for sign? Which bit?
                ReDim Preserve TEST_LIST_TNUM(counter)
                x = i + 2
                If byteArr(1) = 0 And byteArr(0) <> 0 Then
                    TEST_LIST_TNUM(counter) = CStr(byteArr(x) + byteArr(x + 1) * 2 ^ 8 + byteArr(x + 2) * 2 ^ 16 + byteArr(x + 3) * 2 ^ 24)
                Else
                    TEST_LIST_TNUM(counter) = CStr(byteArr(x + 3) + byteArr(x + 2) * 2 ^ 8 + byteArr(x + 1) * 2 ^ 16 + byteArr(x) * 2 ^ 24)
                End If
                
                'TNAME is variable
                x = x + 12 ' length = 1 byte
                Tname_Len = byteArr(x)
                If Tname_Len <> 0 Then
                    For j = x + 1 To x + Tname_Len
                        tname_temp = tname_temp & Chr(byteArr(j))
                    Next j
                Else
                    tname_temp = ""
                End If
                ReDim Preserve TEST_LIST(counter)
                TEST_LIST(counter) = tname_temp
                tname_temp = ""
                
                'Read ALARM ID, byte just after the TNAME to get to the UNIT
                offset = byteArr(i + 14 + Tname_Len + 1)
    
                Tunit_Len = byteArr(x + (Tname_Len + 1) + 1 + 12 + offset) '12 is for the records between Tname and Tunit, 1 is the unit record length of ALARM ID
                For j = x + (Tname_Len + 1) + 1 + 12 + 1 + offset To x + (Tname_Len + 1) + 1 + 12 + offset + Tunit_Len
                    tname_temp = tname_temp & Chr(byteArr(j))
                Next j
                ReDim Preserve TEST_LIST_UNIT(counter)
                TEST_LIST_UNIT(counter) = tname_temp
                tname_temp = ""
    
                i = i + PTR_Len + 2 ' 2 is the record lenth bytes of the previous PTR
                counter = counter + 1
                
            End If
        End If
BypassRecord:
    Next i
    
    If PTR_found = False Then
        MsgBox "Unable to read STDF's Parametric Test Record (PTR), please use the Limit file option instead."
        Exit Function
    End If
    
    '1.1.2.9
    x = 0
    For i = 0 To UBound(TEST_LIST)
        If InStr(1, TEST_LIST(i), ".") <> 0 And InStr(1, TEST_LIST(i), "[") <> 0 And InStr(1, TEST_LIST(i), "]") <> 0 Then
            x = x + 1
        End If
    Next i
    If x = UBound(TEST_LIST) + 1 Then
        GT_STDF = True
    Else
        GT_STDF = False
    End If

ErrorHandler:

End Function

'Update the STDF to reflect extracted limits - 1.1.1.7
Public Function Update_STDF(ByVal sheetname As String)

    On Error GoTo ErrorHandler

    Dim byteArr() As Byte
    Dim fileInt As Integer: fileInt = FreeFile
    Dim FilePath As String
    Dim filename As String
    Dim i As Long, j As Long, x As Long, k As Long, m As Integer
    Dim counter As Integer, n As Long
    Dim PTR_found As Boolean
    Dim tname_temp As String
    Dim PTR_Len As Double 'Long - 1.1.6.0 changed to a larger variable type due to overflow issue
    Dim Tname_Len As Integer
    Dim Tunit_Len As Integer
    Dim offset As Long, tmp As Integer
    Dim temp_str As String, tbox_output As String
    
    Erase TEST_LIST 'clear prior start
    Erase TEST_LIST_TNUM
    
    Dim tnum As String
    Dim Tname As String
    Dim TNAME_DUPLICATE As String
    Dim ll As String
    Dim ul As String
    
    Dim TNUM_Array() As String
    Dim Tname_Array() As String
    Dim LL_Array() As String
    Dim UL_Array() As String
    Dim test_collector() As String
    
    Dim Sing_Array(3) As Integer
    Dim OPT_FLAG As Integer, HexStr As String
    Dim nFileNum As Integer
    
    Dim RES_SCAL As Integer
    Dim LLM_SCAL As Integer
    Dim HLM_SCAL As Integer
    
    tname_temp = ""
    PTR_found = False
    
    FilePath = references.stdf_path.value
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\Desktop\Debbie\EQT3045.02_LT3045HMSE#PBF-ES_L923820.1_S0_T_PRI_ST13_HD2_012319_183349.STDF"
    
    'Load the TNUMs, TNAMEs and Limits from the parser output sheet
    Dim ws As Worksheet, rng As range
    Set ws = Worksheets(sheetname)
    Set rng = ws.range("B2")
    
    tnum = rng.offset(j, 0).value ' initialize loop
    Tname = rng.offset(j, 1).value ' initialize loop
    If rng.offset(j, 1).value = "" Then
        MsgBox Chr(34) & ws & Chr(34) & " doesn't seem to contain anything. Please check!", vbExclamation, "Limit Sheet Error"
        Exit Function
    End If
    
    j = 0
    counter = 0
    'Write each row in the sheet into the text file
    While Tname <> "" Or tnum <> ""
        
        tnum = Trim(rng.offset(j, 0).value)
        Tname = Trim(rng.offset(j, 1).value)
        ll = Trim(rng.offset(j, 2).value)
        ul = Trim(rng.offset(j, 3).value)
        
        ReDim Preserve TNUM_Array(counter)
        TNUM_Array(counter) = tnum
        
        ReDim Preserve Tname_Array(counter)
        Tname_Array(counter) = Tname
        
        ReDim Preserve LL_Array(counter)
        LL_Array(counter) = ll
        
        ReDim Preserve UL_Array(counter)
        UL_Array(counter) = ul
        
        j = j + 1 'move next row
        counter = counter + 1
        
    Wend
    
    Open FilePath For Binary Access Read As #fileInt
    ReDim byteArr(0 To LOF(fileInt) - 1)
    Get #fileInt, , byteArr
    Close #fileInt
    counter = 0
    
    For i = 0 To UBound(byteArr)
        If i < UBound(byteArr) Then
            If byteArr(i) = 15 And byteArr(i + 1) = 10 And i > 2 Then
                PTR_found = True
                'Get the stream length
                If i > 8000000# Then GoTo BypassRecord '1.1.6.0
                
                If byteArr(1) = 0 And byteArr(0) <> 0 Then 'STDF from DLOG has bytes reversed vs. STDF saved from Datatool
                    PTR_Len = byteArr(i - 2) + byteArr(i - 1) * 256
                Else
                    PTR_Len = byteArr(i - 1) + byteArr(i - 2) * 256
                End If
                
                If IsVarArrayEmpty(TNUM_Array) = False Then
                                  
                    'detect if previous test number is already extracted and its corresponding tname is blank, for loop exit
                    
                    If byteArr(1) = 0 And byteArr(0) <> 0 Then
                        temp_str = CStr(byteArr(i + 2) + byteArr(i + 2 + 1) * 2 ^ 8 + byteArr(i + 2 + 2) * 2 ^ 16 + byteArr(i + 2 + 3) * 2 ^ 24)
                    Else
                        temp_str = CStr(byteArr(i + 2 + 3) + byteArr(i + 2 + 2) * 2 ^ 8 + byteArr(i + 2 + 1) * 2 ^ 16 + byteArr(i + 2) * 2 ^ 24)
                    End If
                    
                    If IsVarArrayEmpty(TEST_LIST_TNUM) = False Then
                    
                        For m = 0 To UBound(TEST_LIST_TNUM)
                            If TEST_LIST_TNUM(m) <> "" And m <> counter Then
                            
                                If TEST_LIST_TNUM(m) = temp_str Then
                                    i = i + PTR_Len + 2 ' 2 is the record lenth bytes of the previous PTR
                                    GoTo BypassRecord
                                End If
                            End If
                        Next m
                    
                    End If
                        
                    'TNUM is U*4/UInt32 meaning 4bytes, 1 bit for sign? Which bit?
                    ReDim Preserve TEST_LIST_TNUM(counter)
                    x = i + 2
                    If byteArr(1) = 0 And byteArr(0) <> 0 Then
                        TEST_LIST_TNUM(counter) = CStr(byteArr(x) + byteArr(x + 1) * 2 ^ 8 + byteArr(x + 2) * 2 ^ 16 + byteArr(x + 3) * 2 ^ 24)
                    Else
                        TEST_LIST_TNUM(counter) = CStr(byteArr(x + 3) + byteArr(x + 2) * 2 ^ 8 + byteArr(x + 1) * 2 ^ 16 + byteArr(x) * 2 ^ 24)
                    End If
                    
                    'TNAME is variable
                    x = x + 12 ' length = 1 byte
                    Tname_Len = byteArr(x)
                    If Tname_Len <> 0 Then
                        For j = x + 1 To x + Tname_Len
                            tname_temp = tname_temp & Chr(byteArr(j))
                        Next j
                    Else
                        tname_temp = ""
                    End If
                    ReDim Preserve TEST_LIST(counter)
                    TEST_LIST(counter) = Trim(tname_temp)
                    tname_temp = ""
                    
                    tmp = counter
                    counter = counter + 1
                    
                    offset = byteArr(i + 14 + Tname_Len + 1)
                    
                    For k = 0 To UBound(TNUM_Array) - 1
                    
                        'if tnum and tname match, then patch the limits!
                        If TEST_LIST_TNUM(tmp) = TNUM_Array(k) And TEST_LIST(tmp) = Tname_Array(k) Then
                            
                            '1.1.6.0 - Bug introduced, data scaling has been affected.
                            'Should read the current OPT_FLAG and use "bitwise And" to switch only the needed bits
'                            OPT_FLAG = byteArr(i + 14 + Tname_Len + 1 + offset + 1)
'                            RES_SCAL = byteArr(i + 14 + Tname_Len + 1 + offset + 2) ' Result scaling
'                            LLM_SCAL = byteArr(i + 14 + Tname_Len + 1 + offset + 3) ' Lower limit scaling
'                            HLM_SCAL = byteArr(i + 14 + Tname_Len + 1 + offset + 4) ' Upper limit scaling
                            
'                            If (OPT_FLAG And &H1) = 0 And RES_SCAL <> 0 Then
'                                LLM_SCAL = RES_SCAL
'                                HLM_SCAL = RES_SCAL
'                                If RES_SCAL And &H80 = 0 Then ' if scale is positive
'                                    byteArr(i + 14 + Tname_Len + 1 + offset + 3) = (LLM_SCAL Or &HF0) And &HFF
'                                    byteArr(i + 14 + Tname_Len + 1 + offset + 4) = (HLM_SCAL Or &HF0) And &HFF
'                                Else ' if scale is negative
'                                    byteArr(i + 14 + Tname_Len + 1 + offset + 3) = (LLM_SCAL And &HF) And &HFF
'                                    byteArr(i + 14 + Tname_Len + 1 + offset + 4) = (HLM_SCAL And &HF) And &HFF
'                                End If
'                            End If
                            
                            'Configure OPT_FLAG
'                            If IsNumeric(LL_Array(k)) = True And IsNumeric(UL_Array(k)) = True Then
'                                OPT_FLAG = OPT_FLAG And &H3 '&H2
'                            ElseIf IsNumeric(LL_Array(k)) = False And IsNumeric(UL_Array(k)) = True Then
'                                OPT_FLAG = OPT_FLAG And &H57 '&H56
'                            ElseIf IsNumeric(LL_Array(k)) = True And IsNumeric(UL_Array(k)) = False Then
'                                OPT_FLAG = OPT_FLAG And &HAB '&HAA
'                            Else 'disable both limits
'                                OPT_FLAG = OPT_FLAG And &HFF '&HFE
'                            End If
                            
                            'Configure OPT_FLAG
                            If IsNumeric(LL_Array(k)) = True And IsNumeric(UL_Array(k)) = True Then
                                OPT_FLAG = &H2
                            ElseIf IsNumeric(LL_Array(k)) = False And IsNumeric(UL_Array(k)) = True Then
                                OPT_FLAG = &H56
                            ElseIf IsNumeric(LL_Array(k)) = True And IsNumeric(UL_Array(k)) = False Then
                                OPT_FLAG = &HAA
                            Else 'disable both limits
                                OPT_FLAG = &HFE
                            End If
                            
                            'Modify bitstream OPT_FLAG value
                            'offset = ALARM_ID / C*n
                            byteArr(i + 14 + Tname_Len + 1 + offset + 1) = OPT_FLAG And &HFF 'trim down to 8 bits
                            'byteArr(i + 14 + Tname_Len + 1 + offset + 2) = &H0 'RES_SCAL - remove data scaling to match the limits
                            
                            If LL_Array(k) = "" Or IsNumeric(LL_Array(k)) = False Then 'assign 0
                                LL_Array(k) = "0"
                            End If
                            
                            If UL_Array(k) = "" Or IsNumeric(UL_Array(k)) = False Then 'assign 0
                                UL_Array(k) = "0"
                            End If
                                                
                            ll = Sng2Hex(LL_Array(k))
                            ul = Sng2Hex(UL_Array(k))
                            
                            HexStr = ll
                            If byteArr(1) <> 0 And byteArr(0) = 0 Then
                                Sing_Array(0) = CInt("&H" & Mid(HexStr, 1, 2))
                                Sing_Array(1) = CInt("&H" & Mid(HexStr, 3, 2))
                                Sing_Array(2) = CInt("&H" & Mid(HexStr, 5, 2))
                                Sing_Array(3) = CInt("&H" & Mid(HexStr, 7, 2))
                            Else 'reverse order of bytes (endian thing)
                                Sing_Array(3) = CInt("&H" & Mid(HexStr, 1, 2))
                                Sing_Array(2) = CInt("&H" & Mid(HexStr, 3, 2))
                                Sing_Array(1) = CInt("&H" & Mid(HexStr, 5, 2))
                                Sing_Array(0) = CInt("&H" & Mid(HexStr, 7, 2))
                            End If
                            For j = 0 To 3
                                byteArr(i + 14 + Tname_Len + 1 + offset + 1 + 4 + j) = Sing_Array(j)
                            Next j
                            
                            HexStr = ul
                            If byteArr(1) <> 0 And byteArr(0) = 0 Then
                                Sing_Array(0) = CInt("&H" & Mid(HexStr, 1, 2))
                                Sing_Array(1) = CInt("&H" & Mid(HexStr, 3, 2))
                                Sing_Array(2) = CInt("&H" & Mid(HexStr, 5, 2))
                                Sing_Array(3) = CInt("&H" & Mid(HexStr, 7, 2))
                            Else 'reverse order of bytes (endian thing)
                                Sing_Array(3) = CInt("&H" & Mid(HexStr, 1, 2))
                                Sing_Array(2) = CInt("&H" & Mid(HexStr, 3, 2))
                                Sing_Array(1) = CInt("&H" & Mid(HexStr, 5, 2))
                                Sing_Array(0) = CInt("&H" & Mid(HexStr, 7, 2))
                            End If
                            For j = 0 To 3
                                byteArr(i + 14 + Tname_Len + 1 + offset + 1 + 8 + j) = Sing_Array(j)
                            Next j
                            
                            i = i + PTR_Len + 2 ' 2 is the record length bytes of the previous PTR
                            GoTo BypassRecord
                        End If
                        
                    Next k
                    
                End If
            End If
        End If
BypassRecord:
    Next i
    
    If PTR_found = False Then
        MsgBox "Unable to read STDF's Parametric Test Record (PTR), please use the Limit file option instead."
        Exit Function
    End If
    
'Write modified byte_array to an STDF file:
    FilePath = Replace(FilePath, ".STDF", "")
    FilePath = Replace(FilePath, ".stdf", "")
    filename = FilePath & "_parser_limits.STDF"
    
    ' Delete contents of Filename because the entire file is in memory
    nFileNum = FreeFile
    Open filename For Output As #nFileNum
    Close #nFileNum ' Close the file before opening in Binary mode
    
    ' Open the file
    nFileNum = FreeFile
    Open filename For Binary Lock Read Write As #nFileNum
    
    If (UBound(byteArr) + 1) < 10000 Then
        n = 100
    ElseIf (UBound(byteArr) + 1) < 100000 And (UBound(byteArr) + 1) > 10000 Then
        n = 1000
    ElseIf (UBound(byteArr) + 1) < 1000000 And (UBound(byteArr) + 1) > 100000 Then
        n = 10000
    Else
        n = 100000
    End If
    
    j = UBound(byteArr)
    
    ' Save records
    Post parser_main.output_log, " " & vbCrLf, False
    For i = 0 To UBound(byteArr) 'RecordCount - 1
    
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
      
       If i Mod n = 0 Then
          tbox_output = "Writing modified STDF, " & i / 1000 & "K of " & (j + 1) / 1000 & " KBytes....(" & CInt(((i + 1) / (j + 1)) * 100) & "% Complete)"
          Post parser_main.output_log, tbox_output & vbCrLf, True
          DoEvents
       End If
    
       Put #nFileNum, , byteArr(i)
       
    Next i
    
    ' Close the file
    Close #nFileNum
    
    temp_str = Left(filename, InStrRev(FilePath, "\"))
    filename = Replace(filename, temp_str, "")
'    MsgBox "File " & vbCrLf & vbCrLf & Chr(34) & Filename & Chr(34) & vbCrLf & vbCrLf & "located in " & vbCrLf & vbCrLf & Chr(34) & temp_str & Chr(34) & vbCrLf & vbCrLf & "has been generated which incorporates the limits from the LTX program.", vbInformation, "STDF Patching Complete"

    tbox_output = "STDF file: " & vbCrLf & Chr(34) & filename & Chr(34) & vbCrLf & "located in " & vbCrLf & Chr(34) & temp_str & Chr(34) & vbCrLf & " was successfully generated."
    Post parser_main.output_log, tbox_output & vbCrLf, True

ErrorHandler:

If Error = "File not found" Then
    tbox_output = "ERROR: Failed to write STDF, filename seems too long." & vbCrLf & "              Kindly rename your STDF and try again."
    Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
    DoEvents
ElseIf Error <> "" Then
    tbox_output = "ERROR: Failed to write STDF, something went wrong." & vbCrLf & "              Try to use a Datatool *.lim file as an alternative."
    Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
    DoEvents
End If

End Function
'get the test list from datatool limit file (*.lim)
Public Function Parse_Dtool_LimFile()

    On Error GoTo ErrorHandler

    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim txtStream As TextStream
    Dim TextLine As String
    Dim i As Long
    Dim FilePath As String
    
    Dim Tname As String
    Dim tnum As String
    Dim Unit As String
    
    Dim quote1 As Integer, quote2 As Integer, quote3 As Integer, quote4 As Integer, quote5 As Integer, quote6 As Integer
    
    FilePath = references.dtool_limfile_path.value
    
    Erase TEST_LIST 'clear prior start
    Erase TEST_LIST_TNUM
    Erase TEST_LIST_UNIT
    
    ' Get a FileSystem object
    Set fso = New FileSystemObject
    
    ' get the file you want
    Set txtStream = fso.OpenTextFile(FilePath, ForReading, False)
    
    i = 0 'to offset column for each line
    
    ' Read the file one line at a time
    Do While Not txtStream.AtEndOfStream
    
        TextLine = Trim(txtStream.ReadLine) 'read line
        'increment
        
        If Not (Mid(TextLine, 1, 1) = "#") Then
            
            'Get the test number - between 1st " and 2nd "
            quote1 = InStr(1, TextLine, """")
            quote2 = InStr(quote1 + 1, TextLine, """")
            'extract tnum between the quotes
            tnum = Mid(TextLine, quote1 + 1, quote2 - quote1 - 1)
            
            'get the test name - between 3rd " and 4th "
            quote3 = InStr(quote2 + 1, TextLine, """")
            quote4 = InStr(quote3 + 1, TextLine, """")
            Tname = Mid(TextLine, quote3 + 1, quote4 - quote3 - 1)
            
            'get the unit - between 5th " and 6th "
            quote5 = InStr(quote4 + 1, TextLine, """")
            quote6 = InStr(quote5 + 1, TextLine, """")
            Unit = Mid(TextLine, quote5 + 1, quote6 - quote5 - 1)
            
            If InStr(1, tnum, "-") = 0 Then
            
                ReDim Preserve TEST_LIST(i)
                TEST_LIST(i) = Tname
                
                ReDim Preserve TEST_LIST_TNUM(i)
                TEST_LIST_TNUM(i) = tnum
                
                ReDim Preserve TEST_LIST_UNIT(i)
                TEST_LIST_UNIT(i) = Unit
                
                i = i + 1
            
            End If
            
        End If
        
    Loop

    ' Close file
    txtStream.Close

ErrorHandler:

    Set txtStream = Nothing
    Set fso = Nothing
    
End Function
'get the test list from ltx dlog file (*.dlog)
Public Function Parse_Dlog_File()

    On Error GoTo ErrorHandler

    Dim byteArr() As Byte
    Dim fileInt As Integer: fileInt = FreeFile
    Dim FilePath As String
    Dim i As Long, j As Long, x As Long
    Dim counter64 As Integer
    Dim header_found As Boolean
    Dim test_start As Boolean
    Dim tname_temp As String
    
    Erase TEST_LIST 'clear prior start
    
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\PROJECTS\LTC4300A-2\LTX Dlogs\EQT43002A.03_LTC4300A-2IMS8#PBF-PC_L997704.5_S0_T_PRI_ST27_HD2_030819_223707.DLOG"
    FilePath = references.ltx_dlog_path.value
    
    Open FilePath For Binary Access Read As #fileInt
    ReDim byteArr(0 To LOF(fileInt) - 1)
    Get #fileInt, , byteArr
    Close #fileInt
    
    header_found = False
    test_start = False
    j = 0 'test_list array index
    
    'Read the binary stream in length of 64 bytes.
    For i = 0 To UBound(byteArr) Step 64
        
        'find the last occurence of FF FF 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 (32 bytes), 32 addresses
        If byteArr(i) = 255 And byteArr(i + 1) = 255 _
            And byteArr(i + 3) = 0 And byteArr(i + 6) = 0 And byteArr(i + 9) = 0 And byteArr(i + 12) = 0 And byteArr(i + 15) = 0 _
            And byteArr(i + 18) = 0 And byteArr(i + 21) = 0 And byteArr(i + 24) = 0 And byteArr(i + 30) = 0 And byteArr(i + 32) = 255 _
            And byteArr(i + 33) = 255 And byteArr(i + 35) = 0 And byteArr(i + 40) = 0 And byteArr(i + 45) = 0 And byteArr(i + 50) = 0 Then
            header_found = True
        End If
        
        If header_found = True And i < UBound(byteArr) - 128 Then
            
            If test_start = False And byteArr(i + 64) <> 255 And byteArr(i + 64 + 1) <> 255 And byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) _
                And (byteArr(i + 64 + 10) = 1 Or byteArr(i + 64 + 10) = 2 Or byteArr(i + 64 + 10) = 3 Or byteArr(i + 64 + 10) = 4 Or byteArr(i + 64 + 10) = 5 Or byteArr(i + 64 + 10) = 6) _
                And byteArr(i + 64 + 2) <> 0 And byteArr(i + 64 + 3) <> 0 And byteArr(i + 64 + 4) <> 0 And byteArr(i + 64 + 5) <> 0 And byteArr(i + 64 + 12) <> 0 _
                And byteArr(i + 64 + 32) <> 255 And byteArr(i + 64 + 33) <> 255 Then
                test_start = True
                GoTo NEXT_LOOP
            End If
            
            'start of test list / units extraction
            If test_start = True Then
                
                ' tname starts at byte 13 (using 64 byte width size/block) and ends with bytes 00 00
                ' tname width is 40 chars, 28 bytes
                tname_temp = ""
                For x = 0 To 39 Step 1
                    tname_temp = tname_temp & Chr(byteArr(i + 12 + x))
                    If byteArr(i + 13 + x) = 0 And byteArr(i + 14 + x) = 0 Then
                        If tname_temp = "X DIE LOCATION" Or tname_temp = "Y DIE LOCATION" Or tname_temp = "DIRECTION" Then Exit For
                        ReDim Preserve TEST_LIST(j)
                        TEST_LIST(j) = Trim(tname_temp)
                        j = j + 1
                        Exit For
                    End If
                
                Next x
            
            End If
            
        End If
    
    'terminate loop if no more testnames found
    If header_found = True And test_start = True Then
        'if not 00 01 05
        If Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 1) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 2) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 3) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 4) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 5) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 6) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 7) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 8) And _
            Not (byteArr(i + 64 + 8) = 0 And (byteArr(i + 64 + 9) = 1 Or byteArr(i + 64 + 9) = 6) And byteArr(i + 64 + 10) = 9) Then
            Exit For
        End If
    End If
        
NEXT_LOOP:
    Next i
    
ErrorHandler:
    
    Erase byteArr

End Function

Public Function Read_From_Reference_Sheet()

    On Error GoTo ErrorHandler
    
    Dim f As Integer, i As Integer, test_item As String
    Dim ws_ref As Worksheet, ref_rng As range
    Set ws_ref = Worksheets("Reference")
    Set ref_rng = ws_ref.range("A1")

    Erase TEST_LIST 'clear prior start
    f = 0
    
    'store test list in an array
    For i = 0 To UBound(ws_ref.UsedRange.value)
    
        test_item = ref_rng.offset(i, 0).value
        If test_item <> "" Then
            ReDim Preserve TEST_LIST(f)
            TEST_LIST(f) = test_item
            f = f + 1
        End If

    Next i
    
ErrorHandler:
    
    If f = 0 Then
        MsgBox "No test list found on the 'Reference' Sheet! Please check.", vbCritical, "Notification"
        Exit Function
    End If

End Function

Public Function Try()

    Dim HexString As String, BytesVariant As Variant, num As Single
    
    num = -0.75
    HexString = Sng2Hex(num)
    BytesVariant = Sng2Byte(num)
    
    Call Update_STDF("EQT3045.02")

End Function
