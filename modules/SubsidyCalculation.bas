Attribute VB_Name = "SubsidyCalculation"
Option Explicit
Option Base 0

Dim disbursement() As Double, prin_sch() As Double, int_sch() As Double, default() As Double, recovery() As Double
Dim fees() As Double, losses_nd() As Double, prepayment() As Double, other_out() As Double, other_in() As Double
Dim annual_fees() As Double, upfront_fees() As Double, premiums() As Double, prob_surv() As Double
Dim nperiod As Long, nstep As Long
Dim disbursement_sum  As Double
Dim DL_FCRA As Double, DL_FV As Double, LG_FCRA As Double, LG_FV As Double
Dim FinComp As Double, DfltRecComp_FCRA As Double, DfltRecComp_FV As Double, FeeComp As Double, OtherComp As Double, TotalSubsidy_FCRA As Double, TotalSubsidy_FV As Double
Dim pv_factors_rf As Variant, pv_factors_rp() As Double


Function Subsidy(credit_type As Long, disc_rates As String, periodicity As String, timing As String, approach0 As String, risk_parameter, cf_range As Range, cf_signs As Range, Optional guar_pct As Double = 1)
Attribute Subsidy.VB_Description = "Returns the subsidy and its components"
Attribute Subsidy.VB_ProcData.VB_Invoke_Func = " \n14"
' Program to estimate FCRA and fair-value subsidies
' Code includes several guards to prevent errors that result from the timing of Excel calculations.


    Dim shtDiscountFactors As Worksheet, df_range As Range, df_offset As Long
    Dim approach As Long, rp As Double, rp_1 As Double, multiple As Double, ceiling As Double, override As Long
    Dim cf_no_risk_adjustment() As Double, cf_subject_to_risk_adjustment_rf() As Double, cf_subject_to_risk_adjustment_rp() As Double
    Dim Loan_FCRA As Double, Loan_FV As Double
    Dim Output() As Variant
    Dim period As Long, i As Long
    
    
'***************** REFERENCES TO WORKSHEET: DISCOUNT_FACTORS *****************
    Set shtDiscountFactors = Application.Worksheets("Discount_Factors")
    Set df_range = shtDiscountFactors.Range("B7:B406")
    nperiod = UBound(df_range.Value, 1)
    
'    Define offset from df_range for discount rate selection
    Select Case disc_rates
        Case "CBO": df_offset = 0
        Case "User-defined": df_offset = 10
        Case Else: Exit Function
    End Select
    
'    Define offsets from df_range for periodicity
    Select Case periodicity
        Case "Annual": df_offset = df_offset + 0
        Case "Semiannual": df_offset = df_offset + 3
        Case "Quarterly": df_offset = df_offset + 6
        Case Else: Exit Function
    End Select
    
'    Define offsets from df_range for timing
    Select Case timing
        Case "Beginning": df_offset = df_offset + 0
        Case "Middle": df_offset = df_offset + 1
        Case "End": df_offset = df_offset + 2
        Case Else: Exit Function
    End Select
    
    nperiod = UBound(df_range.Value, 1)
'*****************************************************************************************************


'    Convert fair-value approach to a numeric value and set default values for risk premium (rp) and loss multiple when missing values of the risk parameter
'    Scale risk premium in the first period for the risk-adjusted discount rate approach
    Select Case approach0
    Case "Risk-adjusted discount rate"
        approach = 0
        If risk_parameter = "n.a." Then rp = 0 Else rp = risk_parameter
        Select Case timing
        Case "Beginning": rp_1 = 0
        Case "Middle": rp_1 = rp / 2
        Case Else: rp_1 = rp
        End Select
        multiple = 1
    Case "Loss multiple"
        approach = 1
        rp = 0
        If risk_parameter = "n.a." Then multiple = 1 Else multiple = risk_parameter
    Case Else: Exit Function
    End Select
    

'    Validate periodicity --> used to select discount rates and scale the annual risk premium
    Select Case periodicity
        Case "Annual": nstep = 1
        Case "Semiannual": nstep = 2
        Case "Quarterly": nstep = 4
        Case Else: Exit Function
    End Select
    
    
    Call SubsidyCalculation.ReadCashFlows(credit_type, cf_range, cf_signs)
    Call SubsidyCalculation.GetDiscountFactors(df_range, df_offset, nstep, rp_1, rp)
    
    
'    Determine the FCRA and fair value of the direct loan or loan guarantee
'    Create arrays for cash flows subject to (cf_subject_to_risk_adjustment) and not subject to (cf_no_risk_adjustment) risk adjustment
'    Risk adjustment is applied only to default and recovery cash flows
'    Direct loans, signs for cash flows: principal (+), interest (+), default (-), recovery (+), fees (+), losses_nondefault (-), prepayment (+/-), other_out (+), other_in (+)
'    Loan guarantees, signs for cash flows: default (+), recovery (-), annual_fees (+), upfront_fees (+), premiums (+), other_ out (+), other_in (+)
'    Fair value of loan guarantee: Difference between the value of the risky and risk-free loan (borrow risk-free, lend risky)
'    Cash flows subject to risk adjustment (cf_subject_to_risk_adjustment) adjusts the underlying loan cash flows for the guarantee percentage; loan guarantee cash flows already incorporate the guarantee percentage.

    ReDim cf_no_risk_adjustment(nperiod) As Double, cf_subject_to_risk_adjustment_rf(nperiod) As Double, cf_subject_to_risk_adjustment_rp(nperiod) As Double
    
    disbursement_sum = 0
    Loan_FCRA = 0: Loan_FV = 0
    
    
'   ----- DIRECT LOANS -----
    
    If credit_type = 1 Then
    
        For period = 1 To nperiod
        
            disbursement_sum = disbursement_sum + disbursement(period)
            cf_no_risk_adjustment(period) = fees(period) + losses_nd(period) + prepayment(period) - other_out(period) + other_in(period)
            cf_subject_to_risk_adjustment_rf(period) = prin_sch(period) + int_sch(period)
            cf_subject_to_risk_adjustment_rp(period) = default(period) + recovery(period)
            Loan_FCRA = Loan_FCRA + cf_no_risk_adjustment(period) * pv_factors_rf(period, 1) + cf_subject_to_risk_adjustment_rf(period) * pv_factors_rf(period, 1) + cf_subject_to_risk_adjustment_rp(period) * pv_factors_rf(period, 1)
            Loan_FV = Loan_FV + cf_no_risk_adjustment(period) * pv_factors_rf(period, 1) + cf_subject_to_risk_adjustment_rf(period) * pv_factors_rp(period, 1) + multiple * cf_subject_to_risk_adjustment_rp(period) * pv_factors_rp(period, 1)
            
        Next period
        
'   ----- LOAN GUARANTEES -----
        
    ElseIf credit_type = 0 Then
    
        For period = 1 To nperiod
    
            disbursement_sum = disbursement_sum + disbursement(period)
            cf_no_risk_adjustment(period) = annual_fees(period) + upfront_fees(period) + premiums(period) - other_out(period) + other_in(period)
            cf_subject_to_risk_adjustment_rf(period) = (prob_surv(period) * (prin_sch(period) + int_sch(period)) + prepayment(period)) * guar_pct + default(period)
            cf_subject_to_risk_adjustment_rp(period) = (prob_surv(period) * (prin_sch(period) + int_sch(period)) + prepayment(period)) * guar_pct - recovery(period)
            Loan_FCRA = Loan_FCRA + cf_subject_to_risk_adjustment_rf(period) * pv_factors_rf(period, 1) - cf_subject_to_risk_adjustment_rp(period) * pv_factors_rf(period, 1) - cf_no_risk_adjustment(period) * pv_factors_rf(period, 1)
            Loan_FV = Loan_FV + multiple * cf_subject_to_risk_adjustment_rf(period) * pv_factors_rf(period, 1) - multiple * cf_subject_to_risk_adjustment_rp(period) * pv_factors_rp(period, 1) - cf_no_risk_adjustment(period) * pv_factors_rf(period, 1)
            
        Next period
        
    End If

    DL_FCRA = 0: DL_FV = 0: LG_FCRA = 0: LG_FV = 0

    If credit_type = 1 Then
        DL_FCRA = disbursement_sum - Loan_FCRA
        DL_FV = disbursement_sum - Loan_FV
    ElseIf credit_type = 0 Then
        LG_FCRA = Loan_FCRA
        LG_FV = Loan_FV
    End If
    
    
    Call SubsidyCalculation.SubsidyComponents(credit_type, timing, cf_range, rp, multiple, guar_pct)
    
    
'    Apply ceiling to loss multiple
    ceiling = 0: override = 0
    If disbursement_sum > 0 Then
        If approach = 1 And DfltRecComp_FCRA <> 0 Then
            ceiling = disbursement_sum - (disbursement_sum - TotalSubsidy_FCRA) / 2
            If TotalSubsidy_FV > ceiling Then
                TotalSubsidy_FV = ceiling
                DfltRecComp_FV = TotalSubsidy_FV - FinComp - FeeComp - OtherComp
                multiple = DfltRecComp_FV / DfltRecComp_FCRA
                override = 1
            End If
        End If
    End If
    
    
'    Create output array of subsidy components
    ReDim Output(4, 3)
    
    If disbursement_sum = 0 Then Exit Function
    
    Output(0, 1) = TotalSubsidy_FCRA
    Output(1, 1) = FinComp
    Output(2, 1) = DfltRecComp_FCRA
    Output(3, 1) = FeeComp
    Output(4, 1) = OtherComp
    
    Output(0, 3) = TotalSubsidy_FV
    Output(1, 3) = FinComp
    Output(2, 3) = DfltRecComp_FV
    Output(3, 3) = FeeComp
    Output(4, 3) = OtherComp
    For i = 0 To 4
        Output(i, 0) = Output(i, 1) / disbursement_sum
        Output(i, 2) = Output(i, 3) / disbursement_sum
    Next i
    
    
    Subsidy = Output

End Function

Sub SubsidyComponents(ByVal credit_type, ByVal timing, ByVal cf_range, ByVal rp, ByVal multiple, ByVal guar_pct)
' Determine the subsidy components: financing, default/recovery, fees, losses_nondefault, other
' TotalSubsidy is the result of the Subsidy function --> should be equal to the sum of the components
' Risk adjustment applies to the default/recovery component

' Direct loans
'    Signs for cash flows: principal (+), interest (+), default (-), recovery (+), fees (+), losses_nondefault (-), prepayment (+/-), other_out (+), other_in (+)
'    Financing component: disbursements - PV principal payments - PV interest payments
'    Default/Recovery component: - (PV defaults + PV recoveries)
'    Fee component: - PV fees
'    Other component: PV other outflows - PV losses (nondefault) - PV prepayments - PV other inflows

' Loan guarantees
'    Signs for cash flows: default (+), recovery (-), annual_fees (+), upfront_fees (+), premiums (+), other_ out (+), other_in (+)
'    Default/Recovery component: PV defaults + PV recoveries
'    Fee component: - (PV annual fees + PV upfront fees + PV premiums)
'    Other component: PV other outflows - PV other inflows

    Dim PrinIntComp_RF As Double, PrinIntComp_RP As Double
    Dim DfltRecComp1 As Double, DfltRecComp2_FCRA As Double, DfltRecComp2_FV As Double
    Dim period As Long
    
    FinComp = 0: DfltRecComp_FCRA = 0: DfltRecComp_FV = 0: FeeComp = 0: OtherComp = 0: PrinIntComp_RF = 0: PrinIntComp_RP = 0
    DfltRecComp1 = 0: DfltRecComp2_FCRA = 0: DfltRecComp2_FV = 0
    
    
' ----- DIRECT LOANS -----
    
    If credit_type = 1 Then

        For period = 1 To nperiod
            FinComp = FinComp + (prin_sch(period) + int_sch(period)) * pv_factors_rf(period, 1)
            DfltRecComp_FCRA = DfltRecComp_FCRA - (default(period) + recovery(period)) * pv_factors_rf(period, 1)
            DfltRecComp_FV = DfltRecComp_FV + (multiple * (default(period) + recovery(period))) * pv_factors_rp(period, 1)
            FeeComp = FeeComp - fees(period) * pv_factors_rf(period, 1)
            OtherComp = OtherComp + (other_out(period) - losses_nd(period) - prepayment(period) - other_in(period)) * pv_factors_rf(period, 1)
            PrinIntComp_RF = PrinIntComp_RF + (prin_sch(period) + int_sch(period)) * pv_factors_rf(period, 1)
            PrinIntComp_RP = PrinIntComp_RP + (prin_sch(period) + int_sch(period)) * pv_factors_rp(period, 1)
        Next period
        
        FinComp = disbursement_sum - PrinIntComp_RF
        DfltRecComp_FV = PrinIntComp_RF - PrinIntComp_RP - DfltRecComp_FV
        TotalSubsidy_FCRA = DL_FCRA
        TotalSubsidy_FV = DL_FV
        
' ----- LOAN GUARANTEES -----
    
    ElseIf credit_type = 0 Then
        
        For period = 1 To nperiod
            DfltRecComp1 = DfltRecComp1 + ((prob_surv(period) * (prin_sch(period) + int_sch(period)) + prepayment(period)) * guar_pct + default(period)) * pv_factors_rf(period, 1)
            DfltRecComp2_FCRA = DfltRecComp2_FCRA + ((prob_surv(period) * (prin_sch(period) + int_sch(period)) + prepayment(period)) * guar_pct - recovery(period)) * pv_factors_rf(period, 1)
            DfltRecComp2_FV = DfltRecComp2_FV + ((prob_surv(period) * (prin_sch(period) + int_sch(period)) + prepayment(period)) * guar_pct - recovery(period)) * pv_factors_rp(period, 1)
            FeeComp = FeeComp - (annual_fees(period) + upfront_fees(period) + premiums(period)) * pv_factors_rf(period, 1)
            OtherComp = OtherComp + (other_out(period) - other_in(period)) * pv_factors_rf(period, 1)
        Next period
        
        FinComp = 0
        DfltRecComp_FCRA = DfltRecComp1 - DfltRecComp2_FCRA
        DfltRecComp_FV = multiple * (DfltRecComp1 - DfltRecComp2_FV)
        TotalSubsidy_FCRA = LG_FCRA
        TotalSubsidy_FV = LG_FV
    
    End If

End Sub

Sub ReadCashFlows(ByVal credit_type, ByVal cf_range, ByVal cf_signs)
' Create arrays for individual cashflows
' Direct loans, signs for cash flows: principal (+), interest (+), default (-), recovery (+), fees (+), losses_nondefault (-), prepayment (+/-), other_out (+), other_in (+)
' Loan guarantees, signs for cash flows: default (+), recovery (-), annual_fees (+), upfront_fees (+), premiums (+), other_ out (+), other_in (+)

    Dim cashflows As Variant, cashflows_signs As Variant, period As Long

'    Validate cf_range and create array --> avoids #VALUE errors when an array is temporarily empty
    If cf_range Is Nothing Then Exit Sub
    cashflows = cf_range.Value2
    If IsEmpty(cashflows) Then Exit Sub
    If Not IsArray(cashflows) Then Exit Sub
    
    If cf_signs Is Nothing Then Exit Sub
    cashflows_signs = cf_signs.Value2
    If IsEmpty(cashflows_signs) Then Exit Sub
    If Not IsArray(cashflows_signs) Then Exit Sub

    
    ReDim disbursement(UBound(cashflows, 1)) As Double, prin_sch(UBound(cashflows, 1)) As Double, int_sch(UBound(cashflows, 1)) As Double, default(UBound(cashflows, 1)) As Double, recovery(UBound(cashflows, 1)) As Double
    ReDim fees(UBound(cashflows, 1)) As Double, losses_nd(nperiod) As Double, prepayment(UBound(cashflows, 1)) As Double, other_out(UBound(cashflows, 1)) As Double, other_in(UBound(cashflows, 1)) As Double
    ReDim annual_fees(UBound(cashflows, 1)) As Double, upfront_fees(UBound(cashflows, 1)) As Double, premiums(UBound(cashflows, 1)) As Double, prob_surv(UBound(cashflows, 1)) As Double
    

' ----- DIRECT LOANS -----
    
    If credit_type = 1 Then
    
        For period = 1 To UBound(cashflows, 1)
            disbursement(period) = cashflows(period, 1) * IIf(cashflows_signs(1, 1) = "Positive", 1, -1)
            prin_sch(period) = cashflows(period, 2) * IIf(cashflows_signs(1, 2) = "Positive", 1, -1)
            int_sch(period) = cashflows(period, 3) * IIf(cashflows_signs(1, 3) = "Positive", 1, -1)
            default(period) = cashflows(period, 4) * IIf(cashflows_signs(1, 4) = "Negative", 1, -1)
            recovery(period) = cashflows(period, 5) * IIf(cashflows_signs(1, 5) = "Positive", 1, -1)
            fees(period) = cashflows(period, 6) * IIf(cashflows_signs(1, 6) = "Positive", 1, -1)
            losses_nd(period) = cashflows(period, 7) * IIf(cashflows_signs(1, 7) = "Negative", 1, -1)
            prepayment(period) = cashflows(period, 8) * IIf(cashflows_signs(1, 8) = "Positive", 1, -1)
            other_out(period) = cashflows(period, 9) * IIf(cashflows_signs(1, 9) = "Positive", 1, -1)
            other_in(period) = cashflows(period, 10) * IIf(cashflows_signs(1, 10) = "Positive", 1, -1)
        Next period
    
' ----- LOAN GUARANTEES -----
    
    ElseIf credit_type = 0 Then
    
        For period = 1 To UBound(cashflows, 1)
            disbursement(period) = cashflows(period, 1) * IIf(cashflows_signs(1, 1) = "Positive", 1, -1)
            default(period) = cashflows(period, 2) * IIf(cashflows_signs(1, 2) = "Positive", 1, -1)
            recovery(period) = cashflows(period, 3) * IIf(cashflows_signs(1, 3) = "Negative", 1, -1)
            annual_fees(period) = cashflows(period, 4) * IIf(cashflows_signs(1, 4) = "Positive", 1, -1)
            upfront_fees(period) = cashflows(period, 5) * IIf(cashflows_signs(1, 5) = "Positive", 1, -1)
            premiums(period) = cashflows(period, 6) * IIf(cashflows_signs(1, 6) = "Positive", 1, -1)
            other_out(period) = cashflows(period, 7) * IIf(cashflows_signs(1, 7) = "Positive", 1, -1)
            other_in(period) = cashflows(period, 8) * IIf(cashflows_signs(1, 8) = "Positive", 1, -1)
            prin_sch(period) = cashflows(period, 10)
            int_sch(period) = cashflows(period, 11)
            prepayment(period) = cashflows(period, 12)
            prob_surv(period) = cashflows(period, 13)
        Next period
    
    End If

End Sub

Sub GetDiscountFactors(ByVal df_range, ByVal df_offset, ByVal nstep, ByVal rp_1, ByVal rp)
' Create arrays of single-period discount factors, risk-free and including the risk premium

    Dim period As Long
    
'    Create array from range of discount factors
    pv_factors_rf = df_range.Offset(0, df_offset).Value2

    ReDim pv_factors_rp(UBound(pv_factors_rf), 1) As Double
    
    If pv_factors_rf(1, 1) = 0 Or nstep = 0 Then Exit Sub
    pv_factors_rp(1, 1) = 1 / (1 / pv_factors_rf(1, 1) + rp_1 / 10000 / nstep)
    For period = 2 To UBound(pv_factors_rf, 1)
        If pv_factors_rf(period, 1) = 0 Then Exit Sub
        If pv_factors_rf(period, 1) > 0 Then pv_factors_rp(period, 1) = pv_factors_rp(period - 1, 1) / (pv_factors_rf(period - 1, 1) / pv_factors_rf(period, 1) + rp / 10000 / nstep)
    Next period

End Sub
