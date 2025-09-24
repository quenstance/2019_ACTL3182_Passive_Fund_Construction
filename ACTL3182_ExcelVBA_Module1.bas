Attribute VB_Name = "Module1"
Sub MacroSolverRestrictREstocks()

'Activate Solver - within VBA, "Tools" -> "References" -> "Solver"
Dim i As Integer

Sheets("13. MV Frontier(w&woRErestrict)").Activate

For i = 0 To 55
   
    SolverReset
    'Sum of weights =1
    SolverAdd CellRef:=Range("$AO$12").Offset(i, 0).Address, Relation:=2, FormulaText:="1"
    'Restrict RE stocks weights
    SolverAdd CellRef:=Range("$AP$12").Offset(i, 0).Address, Relation:=1, FormulaText:="$AP$10"
    'Return to equal to our expectation
    SolverAdd CellRef:=Range("$T$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$Q$12").Offset(i, 0).Address
    'Optimisation problem with minimuim variance and by changing weights
    SolverOk SetCell:=Range("$R$12").Offset(i, 0).Address, MaxMinVal:=2, ValueOf:=0, ByChange:=Range("$U$12", "$AN$12").Offset(i, 0).Address, Engine:=1, EngineDesc:="GRG Nonlinear"
    
    'No Short Sales Restriction
    SolverOptions AssumeNonNeg:=False

    'Solve
    SolverSolve (True)
    SolverSolve userFinish:=True
    SolverFinish KeepFinal:=1

Next i

End Sub

Sub MacroSolverRestrictShortSales()

'Activate Solver - within VBA, "Tools" -> "References" -> "Solver"
Dim i As Integer

Sheets("15&16. MVF (RestrictShortSales)").Activate

For i = 0 To 55
    SolverReset
    'Sum of weights =1
    SolverAdd CellRef:=Range("$AO$12").Offset(i, 0).Address, Relation:=2, FormulaText:="1"
    'Return to equal to our expectation
    SolverAdd CellRef:=Range("$T$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$Q$12").Offset(i, 0).Address
    'Optimisation problem with minimuim variance and by changing weights
    SolverOk SetCell:=Range("$R$12").Offset(i, 0).Address, MaxMinVal:=2, ValueOf:=0, ByChange:=Range("$U$12", "$AN$12").Offset(i, 0).Address, Engine:=1, EngineDesc:="GRG Nonlinear"
    
    'Short Sales Restriction (Note that by default, this is true)
    SolverOptions AssumeNonNeg:=True
    
    'Solve & keep result if solution is found and abandon if it isn't found
    result = SolverSolve(True)
    If result = 0 Then
            SolverFinish KeepFinal:=1
    Else
            SolverFinish KeepFinal:=2
            
    End If

    Next i

End Sub
Sub ArraysForMVF18()

Dim i As Integer

Sheets("18. MVF20s+Tbill (NoShortSales)").Activate

For i = 0 To 55
    
    Range("$N$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(MMULT(RC[3]:RC[23],Matrix3),TRANSPOSE(RC[3]:RC[23]))"
    
    Range("$P$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(H.ReturnVec3,TRANSPOSE(RC[1]:RC[21]))"
     
    Next i
End Sub
Sub MacroSolver20TbillsRestrictSS()

'Activate Solver - within VBA, "Tools" -> "References" -> "Solver"
Dim i As Integer

Sheets("18. MVF20s+Tbill (NoShortSales)").Activate

For i = 0 To 55

   SolverReset
    'Sum of weights =1
    SolverAdd CellRef:=Range("$AL$12").Offset(i, 0).Address, Relation:=2, FormulaText:="1"
    'Return to equal to our expectation
    SolverAdd CellRef:=Range("$P$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$M$12").Offset(i, 0).Address
    'Optimisation problem with minimuim variance and by changing weights
    SolverOk SetCell:=Range("$N$12").Offset(i, 0).Address, MaxMinVal:=2, ValueOf:=0, ByChange:=Range("$Q$12", "$AK$12").Offset(i, 0).Address, Engine:=1, EngineDesc:="GRG Nonlinear"
    
    'Short Sales Restriction (Note that by default, this is true)
    SolverOptions AssumeNonNeg:=True
    
    'Solve & keep result if solution is found and abandon if it isn't found
    result = SolverSolve(True)
    If result = 0 Then
            SolverFinish KeepFinal:=1
    Else
            SolverFinish KeepFinal:=2
            
    End If

Next i

End Sub
Sub ArraysForMVF21Unrestricted()

Dim i As Integer

Sheets("21. MVF23(RestrictFundlvl)").Activate

For i = 0 To 55
    
    Range("$M$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(MMULT(RC[3]:RC[24],Matrix4),TRANSPOSE(RC[3]:RC[24]))"
    
    Range("$O$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(H.ReturnVec4,TRANSPOSE(RC[1]:RC[22]))"
     
    Next i
End Sub
Sub MacroSolverUnrestrictedFundingLvl()

'Activate Solver - within VBA, "Tools" -> "References" -> "Solver"
Dim i As Integer

Sheets("21. MVF23(RestrictFundlvl)").Activate

For i = 30 To 55

   SolverReset
    'Sum of weights =1
    SolverAdd CellRef:=Range("$AL$12").Offset(i, 0).Address, Relation:=2, FormulaText:="1"
    'Return to equal to our expectation
    SolverAdd CellRef:=Range("$O$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$L$12").Offset(i, 0).Address
    'Optimisation problem with minimuim variance and by changing weights
    SolverOk SetCell:=Range("$M$12").Offset(i, 0).Address, MaxMinVal:=2, ValueOf:=0, ByChange:=Range("$P$12", "$AK$12").Offset(i, 0).Address, Engine:=1, EngineDesc:="GRG Nonlinear"
    
    'Short Sales Restriction (Note that by default, this is true)
    SolverOptions AssumeNonNeg:=True
    
    'Solve & keep result if solution is found and abandon if it isn't found
    result = SolverSolve(True)
    If result = 0 Then
            SolverFinish KeepFinal:=1
    Else
            SolverFinish KeepFinal:=2
            
    End If


Next i

End Sub

Sub ArraysForMVF21Restricted()

Dim i As Integer

Sheets("21. MVF23(RestrictFundlvl)").Activate

For i = 0 To 55
    
    Range("$AO$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(MMULT(RC[3]:RC[24],Matrix4),TRANSPOSE(RC[3]:RC[24]))"
    
    Range("$AQ$12").Offset(i, 0).Select
    Selection.FormulaArray = _
        "=MMULT(H.ReturnVec4,TRANSPOSE(RC[1]:RC[22]))"
     
    Next i
End Sub
Sub MacroSolverRestrictedFundingLvl()

'Activate Solver - within VBA, "Tools" -> "References" -> "Solver"
Dim i As Integer

Sheets("21. MVF23(RestrictFundlvl)").Activate

For i = 47 To 55

    SolverReset
    'Sum of weights =1
    SolverAdd CellRef:=Range("$BN$12").Offset(i, 0).Address, Relation:=2, FormulaText:="1"
    'Return to equal to our expectation
    SolverAdd CellRef:=Range("$AQ$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$AN$12").Offset(i, 0).Address
    'Constraint Debt fund to 10%
    SolverAdd CellRef:=Range("$BM$12").Offset(i, 0).Address, Relation:=2, FormulaText:=Range("$BO$10").Value
    
    'Optimisation problem with minimuim variance and by changing weights
    SolverOk SetCell:=Range("$AO$12").Offset(i, 0).Address, MaxMinVal:=2, ValueOf:=0, ByChange:=Range("$AR$12", "$BM$12").Offset(i, 0).Address, Engine:=1, EngineDesc:="GRG Nonlinear"
    
    'Short Sales Restriction (Note that by default, this is true)
    SolverOptions AssumeNonNeg:=True
    
    'Solve & keep result if solution is found and abandon if it isn't found
    result = SolverSolve(True)
    If result = 0 Then
            SolverFinish KeepFinal:=1
    Else
            SolverFinish KeepFinal:=2
            
    End If


Next i

End Sub

