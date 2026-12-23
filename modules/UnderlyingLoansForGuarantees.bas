Attribute VB_Name = "UnderlyingLoansForGuarantees"
Option Explicit
Option Base 0

Sub RunAmortizationSchedule()

    Dim program_cell As Range

    Set program_cell = Application.InputBox(prompt:="Select the cell containing the program name", Type:=8)
    Call UnderlyingLoansForGuarantees.EstimateUnderlyingLoanCashFlows(program_cell, full_schedule:=True)
    
End Sub

Sub RunSurvivalProbability()

    Dim program_cell As Range

    Set program_cell = Application.InputBox(prompt:="Select the cell containing the program name", Type:=8)
    Call UnderlyingLoansForGuarantees.EstimateUnderlyingLoanCashFlows(program_cell, full_schedule:=False)
    
End Sub

    
Sub EstimateUnderlyingLoanCashFlows(ByVal program_cell As Range, Optional full_schedule = True)

    Dim shtInput As Worksheet, disbursement_cell1 As Range, default_cell1 As Range, TargetCell_Output As Range
    Dim periodicity As String, guar_pct As Double, IntRate As Double, LoanMaturity As Long, GracePeriod As Long, loan_amortization_text As String, prepayment_rate As Double
    Dim loan_cashflows
    Dim lastrow As Long, disbursement_cashflows, default_cashflows
    Dim LoanType As Long

    
'********************** REFERENCES TO WORKSHEET: LG_SUBSIDY **********************
    Set shtInput = program_cell.Worksheet
    Set disbursement_cell1 = program_cell.Offset(9, 6)
    Set default_cell1 = program_cell.Offset(9, 7)
    
    periodicity = program_cell.Offset(21, 0).Value
    guar_pct = program_cell.Offset(35, 0).Value
    If guar_pct <= 0 Then Exit Sub
    IntRate = program_cell.Offset(36, 0).Value
    LoanMaturity = program_cell.Offset(37, 0).Value
    GracePeriod = program_cell.Offset(38, 0).Value
    loan_amortization_text = program_cell.Offset(39, 0).Value
    prepayment_rate = program_cell.Offset(40, 0).Value
    
    If full_schedule = True Then
        Set TargetCell_Output = program_cell.Offset(9, 14)
        Range(TargetCell_Output, TargetCell_Output.Offset(399, 4)).ClearContents
    ElseIf full_schedule = False Then
        Set TargetCell_Output = program_cell.Offset(9, 18)
        Range(TargetCell_Output, TargetCell_Output.Offset(399, 0)).ClearContents
        loan_cashflows = Range(program_cell.Offset(9, 14), program_cell.Offset(9 + 399, 17)).Value2
    End If
'*****************************************************************************************************
    
    
    lastrow = GetLastRowFromStart(disbursement_cell1)
    disbursement_cashflows = shtInput.Range(disbursement_cell1, shtInput.Cells(lastrow, disbursement_cell1.Column)).Value2
    
    lastrow = GetLastRowFromStart(default_cell1)
    default_cashflows = shtInput.Range(default_cell1, shtInput.Cells(lastrow, default_cell1.Column)).Value2

    
'    Validate loan_amortization_text --> used to select loan amortization method
    Select Case loan_amortization_text
        Case "Standard loans with interest capitalizing at end of grace period": LoanType = 1
        Case "Balloon loans with interest due at maturity": LoanType = 2
        Case "Balloon loans with periodic interest payments": LoanType = 3
        Case Else: Exit Sub
    End Select
    

    If full_schedule = True Then
        Call UnderlyingLoansForGuarantees.CalcAmortizationSchedule(disbursement_cashflows, default_cashflows, periodicity, guar_pct, IntRate, LoanMaturity, GracePeriod, LoanType, prepayment_rate, TargetCell_Output)
    ElseIf full_schedule = False Then
        Call UnderlyingLoansForGuarantees.CalcSurvivalProbability(disbursement_cashflows, default_cashflows, loan_cashflows, periodicity, guar_pct, TargetCell_Output)
    End If
    
End Sub


Sub CalcAmortizationSchedule(ByVal disbursement_cashflows, default_cashflows, periodicity, guar_pct, IntRate, LoanMaturity, GracePeriod, LoanType, prepayment_rate, OutputRange_Amortization)
' Program to estimate the underlying loan cash flows for use in the fair-value estimate of loan guarantees using the risk-adjusted discount rate method.
' Program estimates the unpaid principal balance (UPB), scheduled principal and interest, prepayment cashflows, and survival probability in each period for the underlying loans.
' User assumptions for basic loan parameters: disbursements, loan interest rate, loan maturity, constant (conditional) prepayment rate, and grace period.
' Includes three basic amortization schedules: standard amortization with capitalized interest during the grace period, balloon loans with capitalized interest, and balloon loans with periodic interest payments.

    Dim nstep As Long, n_disbursement As Long, n_default As Long, max_period As Long, period As Long, i As Long
    Dim disbursement() As Double, default() As Double
    Dim CapDisb As Double, CapInt() As Double
    Dim upb() As Double, prin_sch() As Double, int_sch() As Double, prepayment() As Double
    Dim prob_surv() As Double, SurvivingUPB() As Double, LostUPB() As Double
    Dim Output_Array() As Variant
    
    
'    Validate periodicity --> used to scale loan cash flows
    Select Case periodicity
        Case "Annual": nstep = 1
        Case "Semiannual": nstep = 2
        Case "Quarterly": nstep = 4
        Case Else: Exit Sub
    End Select
    
'    If single element in array (returns type mismatch error), set the number of elements to 1.
    On Error Resume Next
    n_disbursement = UBound(disbursement_cashflows, 1)
    If Err.Number <> 0 Then n_disbursement = 1: Err.Clear
    n_default = UBound(default_cashflows, 1)
    If Err.Number <> 0 Then n_default = 1: Err.Clear
    On Error GoTo 0
    
'    Define maximum number of periods
    max_period = n_disbursement + LoanMaturity * nstep
    If n_default > max_period Then max_period = n_default
    
    
    ReDim disbursement(max_period) As Double, default(max_period) As Double
    ReDim CapInt(max_period + GracePeriod * nstep) As Double
    ReDim upb(max_period) As Double, prin_sch(max_period) As Double, int_sch(max_period) As Double, prepayment(max_period) As Double
    ReDim prob_surv(max_period) As Double, SurvivingUPB(max_period) As Double, LostUPB(max_period) As Double
    ReDim Output_Array(max_period - 1, 4) As Variant
    
    If IsArray(disbursement_cashflows) Then
        For period = 1 To n_disbursement
            disbursement(period) = disbursement_cashflows(period, 1)
        Next period
    Else: disbursement(1) = disbursement_cashflows
    End If
    
    If IsArray(default_cashflows) Then
        For period = 1 To n_default
            default(period) = default_cashflows(period, 1)
        Next period
    Else: default(1) = default_cashflows
    End If


    If LoanType = 1 Then
'    Standard principal and interest payments, interest capitalizes at end of grace period
'    --> for loans with single disbursements
         
        For i = 1 To n_disbursement
            CapDisb = 0
            CapDisb = Application.FV(IntRate / nstep, GracePeriod * nstep, 0, -disbursement(i))
            If CapDisb > 0 Then CapInt(i - 1 + GracePeriod * nstep + 1) = CapDisb - disbursement(i)
            For period = GracePeriod * nstep + 1 To LoanMaturity * nstep
                prin_sch(i - 1 + period) = prin_sch(i - 1 + period) - Application.PPmt(IntRate / nstep, period - GracePeriod * nstep, (LoanMaturity - GracePeriod) * nstep, CapDisb)
                int_sch(i - 1 + period) = int_sch(i - 1 + period) - Application.IPmt(IntRate / nstep, period - GracePeriod * nstep, (LoanMaturity - GracePeriod) * nstep, CapDisb)
            Next period
        Next i
        
        
    ElseIf LoanType = 2 Then
'    Balloon loans with interest due at maturity; simple (not compound) interest
       
        For i = 1 To n_disbursement
            prin_sch(i + LoanMaturity * nstep) = disbursement(i)
'            int_sch(i + LoanMaturity * nstep) = Application.FV(IntRate / nstep, LoanMaturity * nstep, 0, -disbursement(i)) - disbursement(i)
            int_sch(i + LoanMaturity * nstep) = IntRate * LoanMaturity * disbursement(i)
        Next i
        
        
    ElseIf LoanType = 3 Then
'    Balloon loans with periodic interest payments
        
        For i = 1 To n_disbursement
            prin_sch(i + LoanMaturity * nstep) = disbursement(i)
            For period = 1 To LoanMaturity * nstep
                int_sch(i + period) = int_sch(i + period) + IntRate / nstep * disbursement(i)
            Next period
        Next i

    End If
        
        
    For period = 1 To n_disbursement + LoanMaturity * nstep
        If period = 1 Then
            upb(period) = disbursement(1)
        Else
            upb(period) = upb(period - 1) + CapInt(period) + disbursement(period) - prin_sch(period - 1)
        End If
    Next period
    

'    Determine the probability of survival (end of period), the surviving principal balance (beginning of period), and the lost UPB in each period
    prob_surv(0) = 1
    For period = 1 To max_period
    
        If upb(period) > 0.0000001 Then
            SurvivingUPB(period) = prob_surv(period - 1) * (upb(period) - disbursement(period)) + disbursement(period)
'            The prepayment rate applies only to loans that have not yet prepaid or defaulted
            prepayment(period) = SurvivingUPB(period) * prepayment_rate / nstep
            If SurvivingUPB(period) > 0 Then
                LostUPB(period) = prepayment(period) + default(period) / guar_pct
                prob_surv(period) = prob_surv(period - 1) * (1 - LostUPB(period) / SurvivingUPB(period))
            Else
                LostUPB(period) = 0
                prob_surv(period) = 0
            End If
        Else
            prob_surv(period) = prob_surv(period - 1)
        End If
'        Guard potential inconsistency from floating rounding
        If prob_surv(period) < 0 Then prob_surv(period) = 0
        If prob_surv(period) > 1 Then prob_surv(period) = 1

        Output_Array(period - 1, 0) = upb(period)
        Output_Array(period - 1, 1) = prin_sch(period)
        Output_Array(period - 1, 2) = int_sch(period)
        Output_Array(period - 1, 3) = prepayment(period)
        Output_Array(period - 1, 4) = prob_surv(period)
        
    Next period
    
    OutputRange_Amortization.Resize(max_period, 5).Value = Output_Array

End Sub


Sub CalcSurvivalProbability(ByVal disbursement_cashflows, default_cashflows, loan_cashflows, periodicity, guar_pct, OutputRange)
'Program to calculate the survival probability in each period from user-input amortization schedules of upb, principal, interest, and prepayment

    Dim nstep As Long, n_disbursement As Long, n_default As Long, last_period As Long, max_period As Long, period As Long
    Dim disbursement() As Double, default() As Double
    Dim upb() As Double, prepayment() As Double
    Dim prob_surv() As Double, SurvivingUPB() As Double, LostUPB() As Double
    Dim Output_Array() As Variant
    
    
'    Validate periodicity --> used to scale loan cash flows
    Select Case periodicity
        Case "Annual": nstep = 1
        Case "Semiannual": nstep = 2
        Case "Quarterly": nstep = 4
        Case Else: Exit Sub
    End Select
    
'    If single element in array (returns type mismatch error), set the number of elements to 1.
    On Error Resume Next
    n_disbursement = UBound(disbursement_cashflows, 1)
    If Err.Number <> 0 Then n_disbursement = 1: Err.Clear
    n_default = UBound(default_cashflows, 1)
    If Err.Number <> 0 Then n_default = 1: Err.Clear
    On Error GoTo 0
    
'    Define maximum number of periods
    For period = UBound(loan_cashflows, 1) To 1 Step -1
        If Abs(loan_cashflows(period, 1)) > 0.0000001 Then last_period = period: Exit For
    Next period
    If last_period = 0 Then Exit Sub
    max_period = last_period
    If n_default > max_period Then max_period = n_default
    
    
    ReDim disbursement(max_period) As Double, default(max_period) As Double
    ReDim upb(max_period) As Double, prepayment(max_period) As Double
    ReDim prob_surv(max_period) As Double, SurvivingUPB(max_period) As Double, LostUPB(max_period) As Double
    ReDim Output_Array(max_period - 1, 0) As Variant


    For period = 1 To n_disbursement
        disbursement(period) = disbursement_cashflows(period, 1)
    Next period
    For period = 1 To n_default
        default(period) = default_cashflows(period, 1)
    Next period
    For period = 1 To max_period
        upb(period) = loan_cashflows(period, 1)
        prepayment(period) = loan_cashflows(period, 4)
    Next period
    
        
'    Determine the probability of survival (end of period), the surviving principal balance (beginning of period), and the lost UPB in each period
    prob_surv(0) = 1
    For period = 1 To max_period
    
        If upb(period) > 0.0000001 Then
            SurvivingUPB(period) = prob_surv(period - 1) * (upb(period) - disbursement(period)) + disbursement(period)
            If SurvivingUPB(period) > 0 Then
                LostUPB(period) = prepayment(period) + default(period) / guar_pct
                prob_surv(period) = prob_surv(period - 1) * (1 - LostUPB(period) / SurvivingUPB(period))
            Else
                LostUPB(period) = 0
                prob_surv(period) = 0
            End If
        Else
            prob_surv(period) = prob_surv(period - 1)
        End If
'        Guard potential inconsistency from floating rounding
        If prob_surv(period) < 0 Then prob_surv(period) = 0
        If prob_surv(period) > 1 Then prob_surv(period) = 1
        
        
        Output_Array(period - 1, 0) = prob_surv(period)
    
    Next period
    
    OutputRange.Resize(max_period, 1).Value = Output_Array

End Sub

Function GetLastRowFromStart(first_cell As Range) As Long

    Dim search_range As Range
    Dim last_cell As Range
    
    Set search_range = first_cell.Parent.Range(first_cell, first_cell.Parent.Cells(first_cell.Parent.Rows.Count, first_cell.Column))
    Set last_cell = search_range.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    
    If Not last_cell Is Nothing Then
        GetLastRowFromStart = last_cell.Row
    Else
        GetLastRowFromStart = first_cell.Row
    End If

End Function
