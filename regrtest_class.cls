VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END

Attribute VB_Name = "cRegrTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private m_wb As Workbook

Private m_strEnv1 As String
Private m_strEnv2 As String
Private strWkDirP As String
Private strEnvFileP(0 To 1) As String

Private bytColStart As Byte
Private bytWsCt As Byte
Private bytEnv1Ct As Byte
Private bytEnv2Ct As Byte

Private lngConcatICol() As Long
Private lngIdenLastR() As Long

Public Sub Init(wbRegr As Workbook, env1Name As String, env2Name As String)

    Set m_wb = wbRegr
    
    m_strEnv1 = env1Name
    m_strEnv2 = env2Name

End Sub

Public Sub CompareTable()

    Call xLookupPrep
    
    Dim i1 As Long
    Dim i2 As Long
    Dim iWs As Byte
    
    For iWs = 0 To (bytWsCt - 1)
    
        If InStr(m_wb.Sheets(iWs + 1).Name, m_strEnv1) <> 0 Then
    
            For i2 = bytEnv1Ct To (bytEnv1Ct + bytEnv2Ct - 1)
            
                With m_wb.Sheets(iWs + 1)
                    .Cells(1, lngConcatICol(iWs) - (-i2 + bytWsCt)) = "is_InPOST_XLOOKUP_" & (i2 - bytEnv1Ct)
                    .Range(.Cells(2, lngConcatICol(iWs) - (-i2 + bytWsCt)), .Cells(lngIdenLastR(iWs), lngConcatICol(iWs) - (-i2 + bytWsCt))).FormulaR1C1 = _
                        "=XLOOKUP(RC[" & (-i2 + bytWsCt) & "],'" & m_wb.Sheets(i2 + 1).Name & "'!R2C" & lngConcatICol(i2) & ":R" & lngIdenLastR(i2) & "C" & lngConcatICol(i2) & ",'" & _
                        m_wb.Sheets(i2 + 1).Name & "'!R2C" & lngConcatICol(i2) & ":R" & lngIdenLastR(i2) & "C" & lngConcatICol(i2) & ",""NA"", 0, 2)=RC[" & (-i2 + bytWsCt) & "]"
                End With
                
                If bytEnv2Ct > 1 Then
                    With m_wb.Sheets(iWs + 1)
                        .Cells(1, 1).Value = "OR (FALSE=Mismatch)"
                        .Range(.Cells(2, 1), .Cells(lngIdenLastR(iWs), 1)).FormulaR1C1 = "=OR(RC[1]:RC[" & (lngConcatICol(iWs) - 2) & "])"
                    End With
                End If
            
            Next i2
            
        ElseIf InStr(m_wb.Sheets(iWs + 1).Name, m_strEnv2) <> 0 Then
        
            For i1 = 0 To (bytEnv1Ct - 1)
            
                With m_wb.Sheets(iWs + 1)
                    .Cells(1, lngConcatICol(iWs) - (-i1 + bytEnv1Ct)) = "is_InPre_XLOOKUP_" & i1
                    .Range(.Cells(2, lngConcatICol(iWs) - (-i1 + bytEnv1Ct)), .Cells(lngIdenLastR(iWs), lngConcatICol(iWs) - (-i1 + bytEnv1Ct))).FormulaR1C1 = _
                        "=XLOOKUP(RC[" & (-i1 + bytEnv1Ct) & "],'" & m_wb.Sheets(i1 + 1).Name & "'!R2C" & lngConcatICol(i1) & ":R" & lngIdenLastR(i1) & "C" & lngConcatICol(i1) & ",'" & _
                        m_wb.Sheets(i1 + 1).Name & "'!R2C" & lngConcatICol(i1) & ":R" & lngIdenLastR(i1) & "C" & lngConcatICol(i1) & ",""NA"", 0, 2)=RC[" & (-i1 + bytEnv1Ct) & "]"
                    .Cells(1, 1).Value = "OR (FALSE=Mismatch)"
                End With
                
                If bytEnv1Ct > 1 Then
                    With m_wb.Sheets(iWs + 1)
                        .Cells(1, 1).Value = "OR (FALSE=Mismatch)"
                        .Range(.Cells(2, 1), .Cells(lngIdenLastR(iWs), 1)).FormulaR1C1 = "=OR(RC[1]:RC[" & (lngConcatICol(iWs) - 2) & "])"
                    End With
                End If
                
            Next i1
            
        End If
    
    Next iWs

End Sub

Private Sub xLookupPrep()

    Dim ws As Worksheet
    Dim iWs As Byte
    
    bytWsCt = m_wb.Sheets.Count
    ReDim lngConcatICol(bytWsCt - 1)
    ReDim lngIdenLastR(bytWsCt - 1)
    
    iWs = 0
    For Each ws In m_wb.Worksheets
    
        lngConcatICol(iWs) = Application.WorksheetFunction.Match("CONCAT", ws.Rows(1), 0)
        lngIdenLastR(iWs) = ws.Cells(1, lngConcatICol(iWs)).End(xlDown).Row
        
        If InStr(ws.Name, m_strEnv1) <> 0 Then
            bytEnv1Ct = bytEnv1Ct + 1
        ElseIf InStr(ws.Name, m_strEnv2) <> 0 Then
            bytEnv2Ct = bytEnv2Ct + 1
        End If
        
        iWs = iWs + 1
    
    Next ws

End Sub

Public Sub CombineDataFile()

    If SetWorkDir() = False Then Exit Sub
    If GetTableFilePath() = False Then Exit Sub
    
    Dim envFileP As Variant
    Dim wbTbl As Workbook
    Dim wsTbl As Worksheet
    Dim iWs As Byte
    Dim bytWsTtl As Byte
    Dim tempRngTbl As Range
    
    iWs = 0
    For Each envFileP In strEnvFileP
    
        Set wbTbl = Workbooks.Open(envFileP)
        bytWsTtl = wbTbl.Sheets.Count
        
        If bytWsTtl = 1 Then
            bytColStart = 3
        ElseIf bytWsTtl > 1 Then
            bytColStart = 3 + bytWsTtl
        End If
        
        For Each wsTbl In wbTbl.Worksheets
        
            iWs = iWs + 1
            If iWs > 1 Then m_wb.Sheets.Add After:=m_wb.Sheets(m_wb.Sheets.Count)
            
            If InStr(Dir(envFileP), "_" & m_strEnv1 & "_") <> 0 Then
                m_wb.Sheets(iWs).Name = m_strEnv1 & "_" & wsTbl.Name
            Else
                m_wb.Sheets(iWs).Name = m_strEnv2 & "_" & wsTbl.Name
            End If
            
            Set tempRngTbl = wsTbl.Cells(1, 1).CurrentRegion
            
            With m_wb.Sheets(iWs)
                .Range(.Cells(1, bytColStart), .Cells(tempRngTbl.Rows.Count, tempRngTbl.Columns.Count + bytColStart - 1)).Value = tempRngTbl.Value
                .Cells(1, bytColStart - 1).Value = "CONCAT"
                .Range(.Cells(2, bytColStart - 1), .Cells(tempRngTbl.Rows.Count, bytColStart - 1)).FormulaR1C1 = _
                    "=CONCAT(RC[1]:RC[" & tempRngTbl.Columns.Count & "])"
            End With
        
        Next wsTbl
        
        wbTbl.Close SaveChanges:=False
    
    Next envFileP

End Sub

Private Function GetTableFilePath() As Boolean
    
    Dim strEnv1FileN As String
    Dim strEnv2FileN As String
    Dim strDataDirP As String
    
    strDataDirP = strWkDirP & "\BIS_DataExport\"
    strEnv1FileN = Dir(strDataDirP & "*" & m_strEnv1 & "*")
    strEnv2FileN = Dir(strDataDirP & "*" & m_strEnv2 & "*")
    
    Dim strPrdAns As String
    
    If strEnv1FileN <> "" And strEnv2FileN <> "" Then
        strEnvFileP(0) = strDataDirP & strEnv1FileN
        strEnvFileP(1) = strDataDirP & strEnv2FileN
        
        strPrdAns = MsgBox("BIS data files found:" & vbNewLine & vbNewLine & _
            "1) " & strEnv1FileN & vbNewLine & _
            "2) " & strEnv2FileN & vbNewLine & vbNewLine & _
            "Proceed?", vbQuestion + vbYesNo)
            
        If strPrdAns = vbNo Then
            MsgBox ("Terminating macro.")
            End
        End If
        GetTableFilePath = True
    Else
        MsgBox ("BIS data files not found. Terminating macro.")
        GetTableFilePath = False
    End If

End Function

Private Function SetWorkDir() As Boolean
    
    Dim strDirName As String
    
    strWkDirP = InputBox("Set the current working directory as", "Current Working Directory")
    strDirName = Dir(strWkDirP, vbDirectory)
    
    If strDirName <> "" Then
        SetWorkDir = True
    Else
        MsgBox ("Inputted current working directory cannot be found. Terminating macro.")
        SetWorkDir = False
    End If

End Function

