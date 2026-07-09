Attribute VB_Name = "Unit_Conv"
Option Explicit
Public Function Convert_Units2(ByVal lim_var_value As String, ByVal target_scale As String, ByVal source_scale As String) As String

    If target_scale = "V" Then
'=== VOltage
        If source_scale = "V" Then
            'Convert_Units = 1
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "V", "")
        End If
        
        If source_scale = "MV" Then
            'Convert_Units = 1E-3
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "MV", "*1E-3")
        End If
        If source_scale = "UV" Then
            'Convert_Units = 1E-6
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "UV", "*1E-6")
        End If
        If source_scale = "NV" Then
            'Convert_Units = 1E-9
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "NV", "*1E-9")
        End If
    
    ElseIf target_scale = "MV" Then
    
        If source_scale = "V" Then
            'Convert_Units = 1000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "V", "*1E+3")
        End If
        If source_scale = "MV" Then
            'Convert_Units = 1
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "MV", "")
        End If
        If source_scale = "UV" Then
            'Convert_Units = 0.001
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "UV", "*1E-3")
        If source_scale = "NV" Then
            'Convert_Units = 0.000001
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "NV", "*1E-6")
        End If
        
    ElseIf target_scale = "UV" Then
    
        If source_scale = "V" Then
            'Convert_Units = 1000000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "V", "*1E+6")
        End If
        If source_scale = "MV" Then
            'Convert_Units = 1000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "MV", "*1E+3")
        End If
        If source_scale = "UV" Then
            'Convert_Units = 1
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "UV", "")
        End If
        If source_scale = "NV" Then
            'Convert_Units = 0.001
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "NV", "*1E-3")
        End If
        
    ElseIf target_scale = "NV" Then
    
        If source_scale = "V" Then
            'Convert_Units = 1000000000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "V", "*1E+9")
        End If
        If source_scale = "MV" Then
            'Convert_Units = 1000000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "MV", "*1E+6")
        End If
        If source_scale = "UV" Then
            'Convert_Units = 1000
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "UV", "*1E+3")
        End If
        If source_scale = "NV" Then
            'Convert_Units = 1
            Convert_Units = Remove_units(lim_var_value) & Replace(lim_var_value, "NV", "")
        End If
'====Current
    ElseIf target_scale = "A" Then
    
        If source_scale = "A" Then Convert_Units = 1
        If source_scale = "MA" Then Convert_Units = 0.001
        If source_scale = "UA" Then Convert_Units = 0.000001
        If source_scale = "NA" Then Convert_Units = 0.000000001
    
    ElseIf target_scale = "MA" Then
    
        If source_scale = "A" Then Convert_Units = 1000
        If source_scale = "MA" Then Convert_Units = 1
        If source_scale = "UA" Then Convert_Units = 0.001
        If source_scale = "NA" Then Convert_Units = 0.000001
        
    ElseIf target_scale = "UA" Then
    
        If source_scale = "A" Then Convert_Units = 1000000
        If source_scale = "MA" Then Convert_Units = 1000
        If source_scale = "UA" Then Convert_Units = 1
        If source_scale = "NA" Then Convert_Units = 0.001
        
    ElseIf target_scale = "NA" Then
    
        If source_scale = "A" Then Convert_Units = 1000000000
        If source_scale = "MA" Then Convert_Units = 1000000
        If source_scale = "UA" Then Convert_Units = 1000
        If source_scale = "NA" Then Convert_Units = 1
        
'==== time
    ElseIf target_scale = "S" Then
    
        If source_scale = "S" Then Convert_Units = 1
        If source_scale = "MS" Then Convert_Units = 0.001
        If source_scale = "US" Then Convert_Units = 0.000001
        If source_scale = "NS" Then Convert_Units = 0.000000001
    
    ElseIf target_scale = "MS" Then
    
        If source_scale = "S" Then Convert_Units = 1000
        If source_scale = "MS" Then Convert_Units = 1
        If source_scale = "US" Then Convert_Units = 0.001
        If source_scale = "NS" Then Convert_Units = 0.000001
        
    ElseIf target_scale = "US" Then
    
        If source_scale = "S" Then Convert_Units = 1000000
        If source_scale = "MS" Then Convert_Units = 1000
        If source_scale = "US" Then Convert_Units = 1
        If source_scale = "NS" Then Convert_Units = 0.001
        
    ElseIf target_scale = "NS" Then
    
        If source_scale = "S" Then Convert_Units = 1000000000
        If source_scale = "MS" Then Convert_Units = 1000000
        If source_scale = "US" Then Convert_Units = 1000
        If source_scale = "NS" Then Convert_Units = 1
        
'=== resistance
    ElseIf target_scale = "OHMS" Or target_scale = "OHM" Then
    
        If source_scale = "OHMS" Or source_scale = "OHM" Then Convert_Units = 1
        If source_scale = "KOHMS" Or source_scale = "KOHM" Then Convert_Units = 1000
        If source_scale = "MOHMS" Or source_scale = "MOHM" Then Convert_Units = 1000000
        If source_scale = "GOHMS" Or source_scale = "GOHM" Then Convert_Units = 1000000000
    
    ElseIf target_scale = "KOHMS" Or target_scale = "KOHM" Then
    
        If source_scale = "OHMS" Or source_scale = "OHM" Then Convert_Units = 0.001
        If source_scale = "KOHMS" Or source_scale = "KOHM" Then Convert_Units = 1
        If source_scale = "MOHMS" Or source_scale = "MOHM" Then Convert_Units = 1000
        If source_scale = "GOHMS" Or source_scale = "GOHM" Then Convert_Units = 1000000
 
    ElseIf target_scale = "MOHMS" Or target_scale = "MOHM" Then
    
        If source_scale = "OHMS" Or source_scale = "OHM" Then Convert_Units = 0.000001
        If source_scale = "KOHMS" Or source_scale = "KOHM" Then Convert_Units = 0.001
        If source_scale = "MOHMS" Or source_scale = "MOHM" Then Convert_Units = 1
        If source_scale = "GOHMS" Or source_scale = "GOHM" Then Convert_Units = 1000
        
    ElseIf target_scale = "GOHMS" Or target_scale = "GOHM" Then
    
        If source_scale = "OHMS" Or source_scale = "OHM" Then Convert_Units = 0.000000001
        If source_scale = "KOHMS" Or source_scale = "KOHM" Then Convert_Units = 0.000001
        If source_scale = "MOHMS" Or source_scale = "MOHM" Then Convert_Units = 0.001
        If source_scale = "GOHMS" Or source_scale = "GOHM" Then Convert_Units = 1

'==== frequency
    ElseIf target_scale = "HZ" Then
    
        If source_scale = "HZ" Then Convert_Units = 1
        If source_scale = "KHZ" Then Convert_Units = 1000
        If source_scale = "MHZ" Then Convert_Units = 1000000
    
    ElseIf target_scale = "KHZ" Then
    
        If source_scale = "HZ" Then Convert_Units = 0.001
        If source_scale = "KHZ" Then Convert_Units = 1
        If source_scale = "MHZ" Then Convert_Units = 1000
 
    ElseIf target_scale = "MHZ" Then
    
        If source_scale = "HZ" Then Convert_Units = 0.000001
        If source_scale = "KHZ" Then Convert_Units = 0.001
        If source_scale = "MHZ" Then Convert_Units = 1
        
    Else
    
        Convert_Units = 1 'for unknown units
        
    End If


End Function

