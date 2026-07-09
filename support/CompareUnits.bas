Attribute VB_Name = "CompareUnits"
Option Explicit
Public Function Compare_Units(ByVal dlog_unit As String, ByVal limit_unit As String) As Boolean

    Dim Accepted_Units As Variant, Unit As Variant, j As Integer
    j = 0
    
    dlog_unit = Trim(dlog_unit)
    limit_unit = Trim(limit_unit)
    
    If dlog_unit = "V" Or dlog_unit = "V/V" Or dlog_unit = "V/MV" Or dlog_unit = "UV" _
                    Or dlog_unit = "NV" Or dlog_unit = "V/NV" Or dlog_unit = "MV" Then
        Accepted_Units = Array("V/V", "V/MV", "MV", "UV", "NV", "V", "V/UV", "V/NV", "MVMV", "VV", "MVV", "VMV", "%", "")
    ElseIf dlog_unit = "A" Or dlog_unit = "MA" Or dlog_unit = "UA" Or dlog_unit = "NA" Or dlog_unit = "PA" Then
        Accepted_Units = Array("A", "MA", "UA", "NA", "PA", "%", "")
    ElseIf dlog_unit = "V/US" Then
        Accepted_Units = Array("V/US", "%", "")
    ElseIf dlog_unit = "V/MS" Then
        Accepted_Units = Array("V/MS", "%", "")
    ElseIf dlog_unit = "DB" Or dlog_unit = "DBM" Then
        Accepted_Units = Array("DB", "DBM", "%", "")
    ElseIf dlog_unit = "HZ" Or dlog_unit = "KHZ" Or dlog_unit = "MHZ" Or dlog_unit = "GHZ" Then
        Accepted_Units = Array("HZ", "KHZ", "MHZ", "GHZ", "%", "")
    ElseIf dlog_unit = "OHMS" Or dlog_unit = "MOHMS" Or dlog_unit = "KOHMS" Or dlog_unit = "OHM" Or dlog_unit = "MOHM" Or dlog_unit = "KOHM" Or dlog_unit = "GOHM" Or dlog_unit = "GOHMS" Then
        Accepted_Units = Array("OHMS", "KOHMS", "MOHMS", "OHM", "KOHM", "MOHM", "GOHM", "GOHMS", "%", "")
    ElseIf dlog_unit = "%" Then
        Accepted_Units = Array("%", "")
    ElseIf dlog_unit = "LSB" Then
        Accepted_Units = Array("LSB", "%", "")
    ElseIf dlog_unit = "PPM" Then
        Accepted_Units = Array("PPM", "%", "")
    ElseIf dlog_unit = "S" Or dlog_unit = "MS" Or dlog_unit = "NS" Or dlog_unit = "US" Or dlog_unit = "PS" Then
        Accepted_Units = Array("S", "MS", "US", "NS", "PS", "%", "")
    Else ' if no units found
        Accepted_Units = Array("V/V", "V/MV", "V/NV", "MV", "UV", "NV", "V", "UA", "NA", "MA", "PA", "A", "DB", "KHZ", _
            "MHZ", "HZ", "MOHMS", "KOHMS", "OHMS", "MOHM", "KOHM", "OHM", "%", "DBM", "NS", "PS", "MS", "US", "LSB", "S", "DGR", "")
    End If
    
    For Each Unit In Accepted_Units
        'if  dlog unit matches limit unit
        If limit_unit = Unit Then
            j = j + 1
            Exit For
        End If
    
    Next Unit
        
    If j > 0 Then
        Compare_Units = True
    Else
        Compare_Units = False
    End If

End Function
