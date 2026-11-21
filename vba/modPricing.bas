Attribute VB_Name = "modPricing"
Option Explicit
' ============================================================
' GetAgeFactor: returns the normalised factor for an age
' from Age_Band_Table. Returns 0 if the age is outside
' all bands (treated as an exit in later years)
' ============================================================
Function GetAgeFactor(age As Long, bandTable As Range) As Double
        Dim b As Long
    GetAgeFactor = 0
    For b = 1 To bandTable.Rows.Count
        If age >= bandTable.Cells(b, 2).Value And age <= bandTable.Cells(b, 3).Value Then
            GetAgeFactor = bandTable.Cells(b, 8).Value
            Exit Function
        End If
    Next b
End Function
' ============================================================
' ProjectClaims: expected claims per employee per year
' Cost = freq x severity x (1+i)^(t-1) x age factor
' Writes the Projection grid and Results yearly table;
' discounts at SGS spot rates (end-of-year payment)
' and writes PV to Results!B2
' ============================================================
Sub ProjectClaims()
    Dim freqMult As Double, rateShift As Double
    Dim ws As Worksheet, outWs As Worksheet
    Dim lastRow As Long, r As Long, t As Long, nYears As Long, totalRow As Long
    Dim empID As String, gender As String
    Dim age As Long, ageNow As Long
    Dim freqM As Double, freqF As Double, severity As Double, medInfl As Double
    Dim freq As Double, ageFactor As Double, inflFactor As Double, expCost As Double
    Dim bandTable As Range
    Dim spotCurve As Range, spotRate As Double, discFactor As Double, yearTotal As Double, pvTotal As Double

    Set ws = Sheets("Census")
    Set outWs = Sheets("Projection")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    freqM = Sheets("Assumptions").Range("Base_Freq_Male").Value
    freqF = Sheets("Assumptions").Range("Base_Freq_Female").Value
    freqMult = Sheets("Assumptions").Range("Freq_Multiplier").Value
    rateShift = Sheets("Assumptions").Range("Rate_Shift").Value
    severity = Sheets("Assumptions").Range("Base_Severity").Value
    medInfl = Sheets("Assumptions").Range("Medical_Inflation").Value
    nYears = Sheets("Assumptions").Range("Projection_Years").Value
    Set bandTable = Sheets("Assumptions").Range("Age_Band_Table")
    Set spotCurve = Sheets("YieldCurve").Range("Spot_Curve")
    If spotCurve.Rows.Count < nYears Then
        MsgBox "Yield curve has fewer terms than projection years. Please extend it."
        Exit Sub
    End If

    outWs.Cells.ClearContents

    outWs.Cells(1, 1).Value = "Employee_ID"
    outWs.Cells(1, 2).Value = "Gender"
    outWs.Cells(1, 3).Value = "Age_Start"
    For t = 1 To nYears
        outWs.Cells(1, 3 + t).Value = "Year_" & t
    Next t

    For r = 2 To lastRow
        empID = ws.Cells(r, 1).Value
        gender = UCase(Trim(ws.Cells(r, 2).Value))
        age = ws.Cells(r, 3).Value

        outWs.Cells(r, 1).Value = empID
        outWs.Cells(r, 2).Value = gender
        outWs.Cells(r, 3).Value = age

        If gender = "M" Then
            freq = freqM
        ElseIf gender = "F" Then
            freq = freqF
        Else
            Debug.Print "WARNING: bad gender at row " & r
            freq = 0
        End If
        
        freq = freq * freqMult

        For t = 1 To nYears
            ageNow = age + (t - 1)
            ageFactor = GetAgeFactor(ageNow, bandTable)
            If ageFactor = 0 And t = 1 Then Debug.Print "WARNING: age outside bands at row " & r

            inflFactor = (1 + medInfl) ^ (t - 1)
            expCost = freq * severity * inflFactor * ageFactor
            outWs.Cells(r, 3 + t).Value = expCost
        Next t
    Next r

    totalRow = lastRow + 2
    outWs.Cells(totalRow, 1).Value = "Total"
    For t = 1 To nYears
        outWs.Cells(totalRow, 3 + t).Value = _
            Application.Sum(outWs.Range(outWs.Cells(2, 3 + t), outWs.Cells(lastRow, 3 + t)))
    Next t
    outWs.Cells(totalRow + 1, 1).Value = "Spot_Rate"
    outWs.Cells(totalRow + 2, 1).Value = "Discount_Factor"
    outWs.Cells(totalRow + 3, 1).Value = "PV_Claims"
    
    Sheets("Results").Range("A10:D40").ClearContents
    Sheets("Results").Range("A10:D10").Value = Array("Year", "Claims", "Discount_Factor", "PV_Claims")
    
    pvTotal = 0
    For t = 1 To nYears
        yearTotal = outWs.Cells(totalRow, 3 + t).Value
        spotRate = spotCurve.Cells(t, 1).Value + rateShift
        discFactor = 1 / (1 + spotRate) ^ t

        outWs.Cells(totalRow + 1, 3 + t).Value = spotRate
        outWs.Cells(totalRow + 2, 3 + t).Value = discFactor
        outWs.Cells(totalRow + 3, 3 + t).Value = yearTotal * discFactor

        Sheets("Results").Cells(10 + t, 1).Value = t
        Sheets("Results").Cells(10 + t, 2).Value = yearTotal
        Sheets("Results").Cells(10 + t, 3).Value = discFactor
        Sheets("Results").Cells(10 + t, 4).Value = yearTotal * discFactor
        
        pvTotal = pvTotal + yearTotal * discFactor
    Next t
    
    outWs.Cells(totalRow + 5, 1).Value = "Total_Undiscounted"
    outWs.Cells(totalRow + 5, 4).Value = Application.Sum(outWs.Range(outWs.Cells(totalRow, 4), outWs.Cells(totalRow, 3 + nYears)))
    outWs.Cells(totalRow + 6, 1).Value = "Total_PV"
    outWs.Cells(totalRow + 6, 4).Value = pvTotal
    
    Sheets("Results").Range("B2").Value = pvTotal

    
End Sub
' ============================================================
' CalcPremium: level annual gross premium
' Annuity-due on the spot curve; equation of value with
' risk margin, fixed expense and % loadings.
' Writes Results!B3:B6
' ============================================================
Sub CalcPremium()
    Dim pvClaims As Double, annuityDue As Double, levelPrem As Double, rateShift As Double
    Dim commRate As Double, expRatio As Double, profitM As Double, riskM As Double, fixedExp As Double
    Dim totalLoad As Double, nYears As Long, t As Long, nEmp As Long
    Dim spotCurve As Range

    pvClaims = Sheets("Results").Range("B2").Value
    commRate = Sheets("Assumptions").Range("Commission_Rate").Value
    expRatio = Sheets("Assumptions").Range("Expense_Ratio").Value
    profitM = Sheets("Assumptions").Range("Profit_Margin").Value
    riskM = Sheets("Assumptions").Range("Risk_Margin").Value
    fixedExp = Sheets("Assumptions").Range("Fixed_Expense").Value
    nYears = Sheets("Assumptions").Range("Projection_Years").Value
    rateShift = Sheets("Assumptions").Range("Rate_Shift").Value
    Set spotCurve = Sheets("YieldCurve").Range("Spot_Curve")
    
    totalLoad = commRate + expRatio + profitM
    If totalLoad >= 1 Then
        MsgBox "Loadings add up to 100% or more. Check assumptions."
        Exit Sub
    End If
    
    annuityDue = 1
    For t = 2 To nYears
        annuityDue = annuityDue + 1 / (1 + spotCurve.Cells(t - 1, 1).Value + rateShift) ^ (t - 1)
    Next t
    
    levelPrem = (pvClaims * (1 + riskM) + fixedExp * annuityDue) / (annuityDue * (1 - totalLoad))
    
    nEmp = Sheets("Census").Cells(Sheets("Census").Rows.Count, "A").End(xlUp).Row - 1

    Sheets("Results").Range("B3").Value = annuityDue
    Sheets("Results").Range("B4").Value = levelPrem
    Sheets("Results").Range("B5").Value = levelPrem / nEmp
    Sheets("Results").Range("B6").Value = pvClaims / (levelPrem * annuityDue)

End Sub
' ============================================================
' RunModel: main entry point (Run Model button)
' Validates census -> projects claims -> calculates premium
' -> stamps Last_Run. Stops if the census has errors.
' ============================================================
Sub RunModel()
    If ValidateCensus() > 0 Then
        MsgBox "Census has errors. Model NOT run." & vbNewLine & "See the Validation sheet."
        Sheets("Validation").Activate
        Exit Sub
    End If

    Call ProjectClaims
    Call CalcPremium
    Sheets("Results").Range("B8").Value = Now
    MsgBox "Model complete. Level premium: S$" & Format(Sheets("Results").Range("B4").Value, "#,##0")
End Sub
' ============================================================
' RunSensitivity: reruns the model for each scenario on the
' Sensitivity sheet. Save -> swap -> run -> record -> restore.
' Error handler restores the assumption if a run fails.
' Only shock input cells, never formula cells.
' ============================================================
Sub RunSensitivity()
    Dim sWs As Worksheet
    Dim lastRow As Long, r As Long
    Dim paramName As String
    Dim origValue As Double, basePrem As Double
    Dim changed As Boolean

    If ValidateCensus() > 0 Then
        MsgBox "Census has errors. Sensitivity NOT run." & vbNewLine & "See the Validation sheet."
        Sheets("Validation").Activate
        Exit Sub
    End If
    
    On Error GoTo ErrHandler

    Set sWs = Sheets("Sensitivity")
    lastRow = sWs.Cells(sWs.Rows.Count, "A").End(xlUp).Row
    sWs.Range("D2:G" & lastRow).ClearContents
    Application.ScreenUpdating = False

    For r = 2 To lastRow
        paramName = Trim(sWs.Cells(r, 2).Value)
        changed = False

        If paramName <> "" Then
            origValue = Sheets("Assumptions").Range(paramName).Value
            Sheets("Assumptions").Range(paramName).Value = sWs.Cells(r, 3).Value
            changed = True
        End If

        Call ProjectClaims
        Call CalcPremium

        sWs.Cells(r, 4).Value = Sheets("Results").Range("B2").Value
        sWs.Cells(r, 5).Value = Sheets("Results").Range("B4").Value
        sWs.Cells(r, 6).Value = Sheets("Results").Range("B6").Value

        If changed Then
            Sheets("Assumptions").Range(paramName).Value = origValue
            changed = False
        End If
    Next r

    basePrem = sWs.Cells(2, 5).Value
    For r = 2 To lastRow
        sWs.Cells(r, 7).Value = sWs.Cells(r, 5).Value / basePrem - 1
    Next r

    Call ProjectClaims
    Call CalcPremium
    
    Sheets("Results").Range("B8").Value = Now

    Application.ScreenUpdating = True
    MsgBox "Sensitivity testing complete: " & (lastRow - 1) & " scenarios."
    Exit Sub

ErrHandler:
    If changed Then Sheets("Assumptions").Range(paramName).Value = origValue
    Application.ScreenUpdating = True
    MsgBox "Error on scenario row " & r & ": " & Err.Description & vbNewLine & _
           "Assumption has been restored. Check the Parameter name."
End Sub
' ============================================================
' LogIssue: writes one row to the Validation sheet
' ============================================================
Sub LogIssue(vWs As Worksheet, rowNum As Long, empID As String, fieldName As String, issue As String, sev As String)
    Dim nextRow As Long
    nextRow = vWs.Cells(vWs.Rows.Count, "A").End(xlUp).Row + 1

    vWs.Cells(nextRow, 1).Value = rowNum
    vWs.Cells(nextRow, 2).Value = empID
    vWs.Cells(nextRow, 3).Value = fieldName
    vWs.Cells(nextRow, 4).Value = issue
    vWs.Cells(nextRow, 5).Value = sev
End Sub
' ============================================================
' ValidateCensus: checks IDs, gender and age before pricing
' Errors stop the model; warnings are logged.
' Returns the number of Errors.
' ============================================================
Function ValidateCensus() As Long
    Dim ws As Worksheet, vWs As Worksheet
    Dim lastRow As Long, r As Long
    Dim empID As String, rawGender As String, gender As String, ageText As String
    Dim minAge As Long, maxAge As Long
    Dim bandTable As Range

    Set ws = Sheets("Census")
    Set vWs = Sheets("Validation")
    Set bandTable = Sheets("Assumptions").Range("Age_Band_Table")
    minAge = bandTable.Cells(1, 2).Value
    maxAge = bandTable.Cells(bandTable.Rows.Count, 3).Value

    vWs.Range("A2:E10000").ClearContents
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        Call LogIssue(vWs, 0, "", "Census", "No employees found", "Error")
    End If
    
    For r = 2 To lastRow
        empID = Trim(CStr(ws.Cells(r, 1).Value))
        rawGender = CStr(ws.Cells(r, 2).Value)
        gender = UCase(Trim(rawGender))
        ageText = Trim(CStr(ws.Cells(r, 3).Value))
        
        If empID = "" Then
            Call LogIssue(vWs, r, empID, "Employee_ID", "Blank ID", "Error")
        ElseIf Application.CountIf(ws.Range("A2:A" & lastRow), empID) > 1 Then
            Call LogIssue(vWs, r, empID, "Employee_ID", "Duplicate ID", "Error")
        End If
        
        If gender <> "M" And gender <> "F" Then
            Call LogIssue(vWs, r, empID, "Gender", "Invalid value: '" & rawGender & "'", "Error")
        ElseIf rawGender <> gender Then
            Call LogIssue(vWs, r, empID, "Gender", "Auto-corrected '" & rawGender & "' to " & gender, "Warning")
        End If

        If ageText = "" Then
            Call LogIssue(vWs, r, empID, "Age", "Blank age", "Error")
        ElseIf Not IsNumeric(ageText) Then
            Call LogIssue(vWs, r, empID, "Age", "Not a number: '" & ageText & "'", "Error")
        ElseIf CDbl(ageText) < minAge Or CDbl(ageText) > maxAge Then
            Call LogIssue(vWs, r, empID, "Age", "Outside rating bands (" & minAge & "-" & maxAge & ")", "Error")
        End If
    Next r

    If Application.CountIf(vWs.Range("E:E"), "Error") + Application.CountIf(vWs.Range("E:E"), "Warning") = 0 Then
        Call LogIssue(vWs, 0, "", "All", "All checks passed", "OK")
    End If

    ValidateCensus = Application.CountIf(vWs.Range("E:E"), "Error")
End Function
