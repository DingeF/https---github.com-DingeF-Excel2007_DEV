


Option Explicit

Private currentStep As Long
Private sheetMap() As Worksheet
Private colMap() As Long
Private selSheet As Worksheet
Private headerRow As Long

Private mCurrentStep As Integer
Private Sub UserForm_Initialize()
    If Not gSetupSheet Is Nothing Then
        Set selSheet = gSetupSheet
        currentStep = 2
    Else
        currentStep = 1
    End If
    LoadStep
    UpdateStepUI
End Sub

Private Sub UpdateStepUI()
    Dim normalColor As Long
    Dim activeColor As Long

    Me.Caption = "级联设置 (" & currentStep & "/4)"

    Select Case currentStep
        Case 1
            Me.lblTitle.Caption = "步骤 1/4：请选择数据工作表"
        Case 2
            Me.lblTitle.Caption = "步骤 2/4：请选择第一列（一级条件）"
        Case 3
            Me.lblTitle.Caption = "步骤 3/4：请选择第二列（二级条件）"
        Case 4
            Me.lblTitle.Caption = "步骤 4/4：请选择第三列（结果列）"
    End Select

    normalColor = RGB(120, 120, 120)
    activeColor = RGB(0, 0, 0)

    Me.lblStep1.Caption = "步骤 1：工作表"
    Me.lblStep2.Caption = "步骤 2：条件列"
    Me.lblStep3.Caption = "步骤 3：结果列"

    Me.lblStep1.Font.Bold = (currentStep = 1)
    Me.lblStep2.Font.Bold = (currentStep = 2 Or currentStep = 3)
    Me.lblStep3.Font.Bold = (currentStep = 4)

    Me.lblStep1.ForeColor = IIf(currentStep = 1, activeColor, normalColor)
    Me.lblStep2.ForeColor = IIf(currentStep = 2 Or currentStep = 3, activeColor, normalColor)
    Me.lblStep3.ForeColor = IIf(currentStep = 4, activeColor, normalColor)

    Me.cmdBack.Enabled = (currentStep > 1)
    If currentStep < 4 Then
        Me.cmdNext.Caption = "下一步"
    Else
        Me.cmdNext.Caption = "完成"
    End If
End Sub

Private Sub LoadStep()
    lstSheets.Clear
    On Error Resume Next
    Erase colMap
    On Error GoTo 0

    Select Case currentStep
        Case 1
            SetupStep1
        Case 2
            SetupStep2
        Case 3
            SetupStep3
        Case 4
            SetupStep4
    End Select
End Sub

Private Sub SetupStep1()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim i As Long

    lblTitle.Caption = "请选择数据工作表"
    cmdBack.Enabled = False
    cmdNext.Caption = "下一步"

    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    i = 0
    For Each ws In wb.Worksheets
        i = i + 1
        ReDim Preserve sheetMap(1 To i)
        Set sheetMap(i) = ws
        lstSheets.AddItem CStr(i) & "：" & ws.name
    Next ws
End Sub

Private Sub SetupStep2()
    lblTitle.Caption = "请选择第一列"
    cmdBack.Enabled = True
    cmdNext.Caption = "下一步"
    LoadColumnsForCurrentSheet
End Sub

Private Sub SetupStep3()
    lblTitle.Caption = "请选择第二列"
    cmdBack.Enabled = True
    cmdNext.Caption = "下一步"
    LoadColumnsForCurrentSheet
End Sub

Private Sub SetupStep4()
    lblTitle.Caption = "请选择第三列"
    cmdBack.Enabled = True
    cmdNext.Caption = "完成"
    LoadColumnsForCurrentSheet
End Sub

Private Sub LoadColumnsForCurrentSheet()
    Dim ur As Range
    Dim lastCol As Long
    Dim lastRow As Long
    Dim firstRow As Long
    Dim col As Long
    Dim i As Long
    Dim headerText As String
    Dim hasData As Boolean
    Dim r As Long
    Dim tv As String

    lstSheets.Clear
    On Error Resume Next
    Erase colMap
    On Error GoTo 0

    If selSheet Is Nothing Then Exit Sub

    On Error Resume Next
    Set ur = selSheet.UsedRange
    On Error GoTo 0
    If ur Is Nothing Then
        MsgBox "工作表 " & selSheet.name & " 中没有数据。", vbExclamation
        Exit Sub
    End If

    firstRow = ur.Row
    lastCol = ur.Columns(ur.Columns.Count).Column
    lastRow = ur.Row + ur.Rows.Count - 1
    headerRow = firstRow

    i = 0
    For col = ur.Columns(1).Column To lastCol
        headerText = CStr(selSheet.cells(firstRow, col).Value)
        hasData = False
        If lastRow >= firstRow + 1 Then
            For r = firstRow + 1 To lastRow
                tv = Trim$(CStr(selSheet.cells(r, col).Value))
                If Len(tv) > 0 Then
                    hasData = True
                    Exit For
                End If
            Next r
        End If

        If Len(Trim$(headerText)) = 0 And Not hasData Then
        Else
            If Len(Trim$(headerText)) = 0 Then headerText = "(空)"
            i = i + 1
            ReDim Preserve colMap(1 To i)
            colMap(i) = col
            lstSheets.AddItem CStr(i) & "：列 " & ColumnLetter(col) & " 标题=" & headerText
        End If
    Next col

    If i = 0 Then
        MsgBox "在工作表 " & selSheet.name & " 中没有可选择的列。", vbExclamation
    End If
End Sub

Private Sub cmdNext_Click()
    Dim idx As Long
    Dim cell As Range

    If lstSheets.ListCount = 0 Then Exit Sub

    Select Case currentStep
        Case 1
            If lstSheets.ListIndex < 0 Then
                MsgBox "请先选择一个工作表。", vbExclamation
                Exit Sub
            End If
            idx = lstSheets.ListIndex + 1
            If idx < 1 Or idx > UBound(sheetMap) Then Exit Sub
            Set selSheet = sheetMap(idx)
            Set gSetupSheet = selSheet
            currentStep = 2
            LoadStep
            UpdateStepUI

        Case 2
            If Not TryGetSelectedColumnCell(cell) Then Exit Sub
            Set gSetupNumCell = cell
            currentStep = 3
            LoadStep
            UpdateStepUI

        Case 3
            If Not TryGetSelectedColumnCell(cell) Then Exit Sub
            Set gSetupTxtCell = cell
            currentStep = 4
            LoadStep
            UpdateStepUI

        Case 4
            If Not TryGetSelectedColumnCell(cell) Then Exit Sub
            Set gSetupStepCell = cell
            gSetupOk = True
            Unload Me
    End Select
End Sub

Private Function TryGetSelectedColumnCell(ByRef cell As Range) As Boolean
    Dim idx As Long
    Dim colIndex As Long

    TryGetSelectedColumnCell = False
    Set cell = Nothing

    If lstSheets.ListIndex < 0 Then
        MsgBox "请先从列表中选择一列。", vbExclamation
        Exit Function
    End If

    idx = lstSheets.ListIndex + 1
    If UBound(colMap) = 0 Then Exit Function
    If idx < 1 Or idx > UBound(colMap) Then Exit Function

    colIndex = colMap(idx)
    Set cell = selSheet.cells(headerRow, colIndex)
    TryGetSelectedColumnCell = True
End Function

Private Sub cmdBack_Click()
    Select Case currentStep
        Case 1
            Exit Sub
        Case 2
            currentStep = 1
        Case 3
            currentStep = 2
        Case 4
            currentStep = 3
    End Select
    LoadStep
    UpdateStepUI
End Sub

Private Sub cmdCancel_Click()
    gSetupOk = False
    Set gSetupSheet = Nothing
    Set gSetupNumCell = Nothing
    Set gSetupTxtCell = Nothing
    Set gSetupStepCell = Nothing
    Unload Me
End Sub
