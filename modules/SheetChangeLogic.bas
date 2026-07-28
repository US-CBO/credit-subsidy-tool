Attribute VB_Name = "SheetChangeLogic"
Option Explicit

' Notes to help restore functionality in the event the worksheet layout changes
' 28: Lending category
' 29: Risk subcategory
' 30: Maturity
' 31: Fair-value approach
' 32: Estimated risk parameter

Sub HandleWorksheetChange(ws As Worksheet, ByVal Target As Range)


    Dim listStr As String, arr As Variant, wasProtected As Boolean
    
    On Error GoTo CleanExit
    
    If Target.CountLarge > 1 Then GoTo CleanExit
    
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect

'    Turn off events to prevent infinite loops
    Application.EnableEvents = False
    
'    Update dependent data validation: B28 (change to lending category) --> B29 (risk subcategory)
    If Not Intersect(Target, ws.Range("B28")) Is Nothing Then
        
        listStr = GetRiskSubcategories(ws.Range("B28").Value)

        With ws.Range("B29")
            .Validation.Delete
            .Value = ""
            
            If Len(listStr) > 0 Then
                
                listStr = Trim(listStr)
        
                .Validation.Add Type:=xlValidateList, _
                    AlertStyle:=xlValidAlertStop, _
                    Operator:=xlBetween, _
                    Formula1:=listStr
        
                ' Set default to first item
                arr = Split(listStr, ",")
                .Value = arr(0)
        
            End If
    
        End With

    End If
    
'    Update dependent data validation: B28:B31 (change to lending category, risk subcategory, maturity, or fair-value approach) --> B32 (estimated risk parameter)
    If Not Intersect(Target, ws.Range("B28:B31")) Is Nothing Then

        With ws.Range("B32")
            If Trim(.Value2) = "" Then
                .Formula2 = "=INDEX(Risk_Parameters," & "MATCH(B28&B29,Lending_Category&Risk_Subcategory,0)," & "MATCH(B30&B31,Maturity&Approach,0))"
            End If
        End With
        
    End If
    
    
CleanExit:
    If wasProtected Then
        ws.Protect UserInterfaceOnly:=True, AllowFiltering:=True
    End If
    Application.EnableEvents = True
    

End Sub

Sub HandleWorksheetSelectionDelete(ws As Worksheet, ByVal Target As Range)
' Restore formula in B32 (estimated risk parameter) if cleared

    On Error GoTo CleanExit
    
    If Not Intersect(Target, ws.Range("B32")) Is Nothing Then GoTo CleanExit
    
    With ws.Range("B32")
        If Not .HasFormula Then
            If Trim(.Value2) = "" Then
                .Formula2 = "=INDEX(Risk_Parameters," & "MATCH(B28&B29,Lending_Category&Risk_Subcategory,0)," & "MATCH(B30&B31,Maturity&Approach,0))"
            End If
        End If
    End With
    
    
CleanExit:
    Application.EnableEvents = True

End Sub

Public Function GetRiskSubcategories(ByVal credit_type As String) As String

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

'    Commercial loans
    dict.Add "Commercial loans", Join(Array("AAA", "AAA-", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-", "BB+", "BB", "BB-", "B+", "B", "B-", "Below B-"), ",")

'    Consumer loans
    dict.Add "Consumer loans", Join(Array("Very low risk", "Low risk", "Moderate risk", "High risk"), ",")

'    Student loans
    dict.Add "Student loans", Join(Array("Very low risk", "Low risk", "Moderate risk", "High risk", "Very high risk"), ",")

'    Housing and real estate loans
    dict.Add "Housing and real estate loans", Join(Array("Low risk", "Moderate risk", "High risk"), ",")

    If dict.exists(credit_type) Then
        GetRiskSubcategories = dict(credit_type)
    Else
        GetRiskSubcategories = ""
    End If

End Function

Public Sub ProtectModelSheets()
' VBA usually cannot modify validation/formulas unless the sheet is protected with UserInterfaceOnly:=True

    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets

        If ws.Name = "DL_Subsidy" Or ws.Name = "LG_Subsidy" Then
        
            If ws.ProtectContents Then ws.Unprotect

            ws.Protect UserInterfaceOnly:=True, AllowFiltering:=True

        End If

    Next ws

End Sub
