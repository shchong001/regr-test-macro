Attribute VB_Name = "RegrTblChck"
Option Explicit

Sub Main_RegrTblCheck()

    Dim wb As Workbook
    Set wb = ActiveWorkbook
    
    With Application
        .ScreenUpdating = False
        .Calculation = xlCalculationManual
    End With
    
    Dim startTime As Single
    Dim timeElapsed As Single
    
    startTime = Timer
    
    Dim wbRegrTest As New cRegrTest
    Call wbRegrTest.Init(wb, "PRE", "POST")
    Call wbRegrTest.CombineDataFile
    Call wbRegrTest.CompareTable
    
    With Application
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
    End With
    
    timeElapsed = Timer - startTime
    Debug.Print "Time taken to run: " & timeElapsed & "s"

End Sub
