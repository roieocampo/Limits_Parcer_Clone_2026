Attribute VB_Name = "Limits_Array"
Option Explicit
Public LIMITS_DATA_ARR(100, 2) As Variant
'This sub is developed to extract limits from Sta. Clara programs
Public Function Extract_Limits_from_Array(ByVal I8_Selector As Integer, ByVal line_array As Variant)
    
    Dim x As Long, Line As String, s As Integer, t As Integer, string_arr() As String
    Dim l As String, trimmed As String, trimmed2 As String, index_found As Boolean, limits_found As Boolean
    Dim limits_data(100, 2) As Variant, data_index As Integer, UL_data As String, LL_data As String
    Dim i As Integer, valid_string() As String, j As Integer
    
    'REM               !           [ BBIS ]   [ ABIS ]   [ Q.A. ]
    'REM          PASS !   DATA    MAX ,MIN   MAX ,MIN   MAX ,MIN
    '1200    Rem   (9) ! \ TEST # 1, "ISY ANALOG @ VS=+5,+5/0V"
    '1210    Rem       ! \ DATA 5
    '1220    Rem       !
    '1230    Rem   1   ! \ DATA 6.45MA ,0.1MA ,6.45MA ,0.1MA ,6.5MA ,0.1MA
    
    'DATA 5  = L (Selector of rows/test block)
    'DATA (with limits), A,B,C,D,E,F = indexes of the Array
    'DATA 9999 = TERMINATION/End of the array
    
    'NEW: Multiple limits depending on Binning
    '23000    IF A>X(L) OR A<Y(L) THEN FAIL \ RETURN
    '23010    IF A>X(L+1) OR A<Y(L+1) THEN FAIL \ DISQ BINS 1,2 \ RETURN
    '23020    IF A>X(L+2) OR A<Y(L+2) THEN FAIL \ DISQ BINS 1 \ K9=1
    
    
    'Just needs to extract the pair based on the selector as well as the "L" for the test block
    'Looks like a 3 dimensioned array is needed
    '       0   1   2
    'ARRAY( L, UL, LL)
    'ARRAY( L, UL, LL)
    'ARRAY( L, UL, LL)
    data_index = 0
    index_found = False
    limits_found = False
    
    For x = 0 To UBound(line_array)
    
        Line = Trim(line_array(x))
        
        valid_string = Split(Line, "\")
        
        For j = 0 To UBound(valid_string)
        
            s = InStr(1, valid_string(j), "REM ") + InStr(1, valid_string(j), "REMDLOG ") + InStr(1, valid_string(j), "REMIF ") _
                    + InStr(1, valid_string(j), "REMMODE")
            If s > 0 Then
                valid_string(j) = "" ' blank the string if REM is detected
            End If
            
            If valid_string(j) <> "" Then
            
                s = InStr(1, valid_string(j), "DATA ")
                t = InStr(1, valid_string(j), ",")
                If s > 0 And InStr(1, Line, "9999") <> 0 Then GoTo EXIT_LOOP
                If s > 0 Then trimmed = Mid(valid_string(j), s, Len(valid_string(j)) - s + 1)
                'typical length of L -DATA string: 8-9 max including space between
                If s > 0 And Len(trimmed) < 15 And t = 0 And Strip(trimmed, True) <> "" Then
                    'strip off the DATA string and leave the number
                    l = Trim(Strip(trimmed, True))
                    index_found = True
                End If
                If s > 0 And t > 0 And Strip(trimmed, True) <> "" And index_found = True Then
                    trimmed2 = Trim(Mid(valid_string(j), s + 4, Len(valid_string(j)) - s + 1))
                    string_arr() = Split(trimmed2, ",")
                    For i = 0 To UBound(string_arr)
                        string_arr(i) = Trim(string_arr(i))
                    Next i
                    If I8_Selector <= (UBound(string_arr) + 1) / 2 Then 'to avoid out of range
                        UL_data = string_arr(I8_Selector * 2 - 2)
                        LL_data = string_arr(I8_Selector * 2 - 1)
                    Else
                        UL_data = ""
                        LL_data = ""
                    End If
                    limits_found = True
                End If
                If index_found = True And limits_found = True Then
                    'ReDim Preserve limits_data(data_index, 0)
                    LIMITS_DATA_ARR(data_index, 0) = l
                    'ReDim Preserve limits_data(data_index, 1)
                    LIMITS_DATA_ARR(data_index, 1) = UL_data
                    'ReDim Preserve limits_data(data_index, 2)
                    LIMITS_DATA_ARR(data_index, 2) = LL_data
                    data_index = data_index + 1
                    index_found = False
                    limits_found = False
                End If
            
            End If 'valid str
            
        Next j
    
    Next x
    
EXIT_LOOP:

    Erase line_array 'remove the contents of the variant array to save memory

End Function
