Attribute VB_Name = "Unit_Conversion"
Option Explicit
Public Function Convert_Units(ByVal lim_var_value As String, ByVal target_scale As String) As String

    Call Add_Unit(lim_var_value, lim_var_value)
    'Call Remove_Parentheses(lim_var_value, lim_var_value)

    If target_scale = "V" Then
    
'=== VOltage
        'Convert_Units = 1E-3
        lim_var_value = Replace(lim_var_value, "MV", "*0.001")
        'Convert_Units = 1E-6
        lim_var_value = Replace(lim_var_value, "UV", "*0.000001")
        'Convert_Units = 1E-9
        lim_var_value = Replace(lim_var_value, "NV", "*0.000000001")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "V", "")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
    
    ElseIf target_scale = "MV" Then

        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MV", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "UV", "*0.001")
        'Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "NV", "*0.000001")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "V", "*1000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "UV" Then

        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "MV", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "UV", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "NV", "*0.001")
        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "V", "*1000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "NV" Then

        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MV", "*1000000")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "UV", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "NV", "")
        'Convert_Units = 1000000000
        lim_var_value = Replace(lim_var_value, "V", "*1000000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7

'====Current
    ElseIf target_scale = "A" Then
        
        'Convert_Units = 1E-3
        lim_var_value = Replace(lim_var_value, "MA", "*0.001")
        'Convert_Units = 1E-6
        lim_var_value = Replace(lim_var_value, "UA", "*0.000001")
        'Convert_Units = 1E-9
        lim_var_value = Replace(lim_var_value, "NA", "*0.000000001")
        'Convert_Units = 1E-12
        lim_var_value = Replace(lim_var_value, "PA", "*0.000000000001")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "A", "")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
    
    ElseIf target_scale = "MA" Then

        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MA", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "UA", "*0.001")
        'Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "NA", "*0.000001")
        'Convert_Units =
        lim_var_value = Replace(lim_var_value, "PA", "*0.000000001")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "A", "*1000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7

        
    ElseIf target_scale = "UA" Then

        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "MA", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "UA", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "NA", "*0.001")
        'Convert_Units =
        lim_var_value = Replace(lim_var_value, "PA", "*0.000001")
        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "A", "*1000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7

        
    ElseIf target_scale = "NA" Then

        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MA", "*1000000")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "UA", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "NA", "")
        'Convert_Units =
        lim_var_value = Replace(lim_var_value, "PA", "*0.001")
        'Convert_Units = 1000000000
        lim_var_value = Replace(lim_var_value, "A", "*1000000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
        
    ElseIf target_scale = "PA" Then

        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MA", "*1000000000")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "UA", "*1000000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "NA", "*1000")
        'Convert_Units =
        lim_var_value = Replace(lim_var_value, "PA", "")
        'Convert_Units = 1000000000
        lim_var_value = Replace(lim_var_value, "A", "*1000000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
'==== time
    ElseIf target_scale = "S" Then

        'Convert_Units = 1E-3
        lim_var_value = Replace(lim_var_value, "MS", "*0.001")
        'Convert_Units = 1E-6
        lim_var_value = Replace(lim_var_value, "US", "*0.000001")
        'Convert_Units = 1E-9
        lim_var_value = Replace(lim_var_value, "NS", "*0.000000001")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "S", "")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    
    ElseIf target_scale = "MS" Then

        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MS", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "US", "*0.001")
        'Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "NS", "*0.000001")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "S", "*1000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "US" Then

        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "MS", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "US", "")
        'Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "NS", "*0.001")
        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "S", "*1000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "NS" Then

        'Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MS", "*1000000")
        'Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "US", "*1000")
        'Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "NS", "")
        'Convert_Units = 1000000000
        lim_var_value = Replace(lim_var_value, "S", "*1000000000")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
        
'=== resistance
    ElseIf target_scale = "OHMS" Or target_scale = "OHM" Then

        'If source_scale = "KOHMS" Then Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "KOHMS", "*1000")
        lim_var_value = Replace(lim_var_value, "KOHM", "*1000")
        'If source_scale = "MOHMS" Then Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MOHMS", "*1000000")
        lim_var_value = Replace(lim_var_value, "MOHM", "*1000000")
        'If source_scale = "GOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "GOHMS", "*1000000000")
        lim_var_value = Replace(lim_var_value, "GOHM", "*1000000000")
        'If source_scale = "OHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "OHMS", "")
        lim_var_value = Replace(lim_var_value, "OHM", "")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
    
    ElseIf target_scale = "KOHMS" Or target_scale = "KOHM" Then

        'If source_scale = "KOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "KOHMS", "")
        lim_var_value = Replace(lim_var_value, "KOHM", "")
        'If source_scale = "MOHMS" Then Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "MOHMS", "*1000")
        lim_var_value = Replace(lim_var_value, "MOHM", "*1000")
        'If source_scale = "GOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "GOHMS", "*1000000")
        lim_var_value = Replace(lim_var_value, "GOHM", "*1000000")
        'If source_scale = "OHMS" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "OHMS", "*0.001")
        lim_var_value = Replace(lim_var_value, "OHM", "*0.001")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
 
    ElseIf target_scale = "MOHMS" Or target_scale = "MOHM" Then
    
        'If source_scale = "KOHMS" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "KOHMS", "*0.001")
        lim_var_value = Replace(lim_var_value, "KOHM", "*0.001")
        'If source_scale = "MOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MOHMS", "")
        lim_var_value = Replace(lim_var_value, "MOHM", "")
        'If source_scale = "GOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "GOHMS", "*1000")
        lim_var_value = Replace(lim_var_value, "GOHM", "*1000")
        'If source_scale = "OHMS" Then Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "OHMS", "*0.000001")
        lim_var_value = Replace(lim_var_value, "OHM", "*0.000001")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "GOHMS" Or target_scale = "GOHM" Then
    
        'If source_scale = "KOHMS" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "KOHMS", "*0.000001")
        lim_var_value = Replace(lim_var_value, "KOHM", "*0.000001")
        'If source_scale = "MOHMS" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MOHMS", "*0.001")
        lim_var_value = Replace(lim_var_value, "MOHM", "*0.001")
        'If source_scale = "GOHMS" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "GOHMS", "")
        lim_var_value = Replace(lim_var_value, "GOHM", "")
        'If source_scale = "OHMS" Then Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "OHMS", "*0.000000001")
        lim_var_value = Replace(lim_var_value, "OHM", "*0.000000001")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7

'==== frequency
    ElseIf target_scale = "HZ" Then
    

        'If source_scale = "KHZ" Then Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "KHZ", "*1000")
        'If source_scale = "MHZ" Then Convert_Units = 1000000
        lim_var_value = Replace(lim_var_value, "MHZ", "*1000000")
        'If source_scale = "HZ" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "HZ", "")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
    
    ElseIf target_scale = "KHZ" Then

        'If source_scale = "KHZ" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "KHZ", "")
        'If source_scale = "MHZ" Then Convert_Units = 1000
        lim_var_value = Replace(lim_var_value, "MHZ", "*1000")
        'If source_scale = "HZ" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "HZ", "*0.001")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
 
    ElseIf target_scale = "MHZ" Then

        'If source_scale = "KHZ" Then Convert_Units = 0.001
        lim_var_value = Replace(lim_var_value, "KHZ", "*0.001")
        'If source_scale = "MHZ" Then Convert_Units = 1
        lim_var_value = Replace(lim_var_value, "MHZ", "")
        'If source_scale = "HZ" Then Convert_Units = 0.000001
        lim_var_value = Replace(lim_var_value, "HZ", "*0.000001")
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "%" Then
        
        If InStr(1, lim_var_value, "%") = 0 And InStr(1, lim_var_value, "(") = 0 And InStr(1, lim_var_value, ")") = 0 Then '1.1.6.2
            lim_var_value = lim_var_value & "*100" 'added 1.1.5.5
        Else
            lim_var_value = Replace(lim_var_value, "%", "")
        End If
        
    ElseIf target_scale = "V/US" Then
        
        lim_var_value = Replace(lim_var_value, "V/US", "") 'added 2/28/19
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "V/MS" Then
        
        lim_var_value = Replace(lim_var_value, "V/MS", "") 'added 6/6/19
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.6.5
        
    ElseIf target_scale = "DB" Then
        
        lim_var_value = Replace(lim_var_value, "DB", "") 'added 2/28/19
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "LSB" Then
        
        lim_var_value = Replace(lim_var_value, "LSB", "") 'added 6/17/19
        lim_var_value = Replace(lim_var_value, "MLSB", "*1000") 'added 6/17/19
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "MLSB" Then
        
        lim_var_value = Replace(lim_var_value, "MLSB", "") 'added 6/17/19
        lim_var_value = Replace(lim_var_value, "LSB", "*0.001") 'added 6/17/19
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    'The great TE did not put any unit in his datalog
    ElseIf target_scale = "" Then
    
        'just convert to VOLTS
        If (InStr(1, lim_var_value, "MV") > 0 Or InStr(1, lim_var_value, "NV") > 0 Or InStr(1, lim_var_value, "V") > 0) _
            And (InStr(1, lim_var_value, "S") = 0 And InStr(1, lim_var_value, "A") = 0 And InStr(1, lim_var_value, "HZ") = 0) Then
            'Convert_Units = 1E-3
            lim_var_value = Replace(lim_var_value, "MV", "*0.001")
            'Convert_Units = 1E-6
            lim_var_value = Replace(lim_var_value, "UV", "*0.000001")
            'Convert_Units = 1E-9
            lim_var_value = Replace(lim_var_value, "NV", "*0.000000001")
            'Convert_Units = 1
            lim_var_value = Replace(lim_var_value, "V", "")
            
            lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
            
        End If
        
        'just convert to AMPS
        If (InStr(1, lim_var_value, "A") > 0 Or InStr(1, lim_var_value, "MA") > 0 Or InStr(1, lim_var_value, "UA") > 0 _
            Or InStr(1, lim_var_value, "NA") > 0 Or InStr(1, lim_var_value, "PA") > 0) _
            And (InStr(1, lim_var_value, "S") = 0 And InStr(1, lim_var_value, "V") = 0 And InStr(1, lim_var_value, "HZ") = 0) Then
            'Convert_Units = 1000000
            lim_var_value = Replace(lim_var_value, "MA", "*1000000")
            'Convert_Units = 1000
            lim_var_value = Replace(lim_var_value, "UA", "*1000")
            'Convert_Units = 1
            lim_var_value = Replace(lim_var_value, "NA", "")
            'Convert_Units =
            lim_var_value = Replace(lim_var_value, "PA", "*0.001")
            'Convert_Units = 1000000000
            lim_var_value = Replace(lim_var_value, "A", "*1000000000")
            
            lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
            
        End If
        
    ElseIf target_scale = "PPM" Then
    
        lim_var_value = Replace(lim_var_value, "PPM", "") '1.0.3.6
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") 'added 1.0.5.7
        
    ElseIf target_scale = "V/MV" Then
    
        lim_var_value = Replace(lim_var_value, "V/MV", "") '1.0.9.4
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") '1.0.9.4
        
    ElseIf target_scale = "DGR" Then
    
        lim_var_value = Replace(lim_var_value, "DGR", "") '1.0.9.4
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") '1.0.9.4
        
    ElseIf target_scale = "V/V" Then
    
        lim_var_value = Replace(lim_var_value, "V/V", "") '1.1.7.3
        
        lim_var_value = Replace(lim_var_value, "%", "*0.01") '1.1.7.3
    
    Else
    
        lim_var_value = lim_var_value
        
    End If

    Convert_Units = lim_var_value

End Function

Public Function Check4CellAdd(ByVal strline As String) As Boolean

    Dim y As String, j As String, k As String, h As Integer, i As String, m As String
    
    i = 0
    If strline <> "" Then
               
        For h = 1 To Len(strline)
        m = Mid(strline, h, 5)
        y = Mid(strline, h, 4)
        j = Mid(strline, h, 3)
        k = Mid(strline, h, 2)
        
            '           A1                        A12                      AA12                             AA123                           B123
            If k Like "[A-Za-z][0-9]" Or j Like "[A-Za-z]##" Or y Like "[A-Za-z][A-Za-z]##" Or m Like "[A-Za-z][A-Za-z]###" Or y Like "[A-Za-z]###" Then
                i = i + 1
            End If
                
            If i > 0 Then
                Check4CellAdd = True
            Else
                Check4CellAdd = False
            End If
        
        Next h
        
    End If

End Function
