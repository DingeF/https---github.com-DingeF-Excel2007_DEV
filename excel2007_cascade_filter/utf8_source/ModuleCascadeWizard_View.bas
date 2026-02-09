Attribute VB_Name = "ModuleCascadeWizard"
Option Explicit

' ==========================================================================================
' 模块：ModuleCascadeWizard
' 功能：处理三级级联筛选的向导逻辑、自动匹配Sheet页以及核心流程控制
' ==========================================================================================

Public gSetupOk As Boolean
Public gSetupSheet As Worksheet
Public gSetupNumCell As Range
Public gSetupTxtCell As Range
Public gSetupStepCell As Range

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long

Private gClickX As Long
Private gClickY As Long
Private gHasClickPos As Boolean

Public gNumGroupStart As Double
Public gNumGroupEnd As Double
Public gColumnCancelled As Boolean
Public gUseNumericGrouping As Boolean

Public gNumColSheet As String
Public gNumColFirstDataRow As Long
Public gNumColLastDataRow As Long
Public gNumColIndex As Long

Public gTextChosen As String
Public gTextChosenFlag As Boolean
Public gTextOptionCount As Long
Public gTextOptions() As String

Public gStepChosenValue As String
Public gStepChosenOk As Boolean
Public gStepOptionCount As Long
Public gStepOptions() As String

Public gTextFormBack As Boolean

Private gStepChosenAddress As String
Public gTxtColIndex As Long
Public gStepColIndex As Long

' ==========================================================================================
' 菜单管理 (Menu Management)
' ==========================================================================================

Public Sub AddCascadeCellMenu()
    Dim cb As CommandBar
    Dim ctl As CommandBarControl

    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    On Error GoTo 0
    If cb Is Nothing Then Exit Sub

    ' 先删除旧的菜单项，防止重复
    On Error Resume Next
    Do
        Set ctl = cb.FindControl(Tag:="CascadeFillFromCell")
        If ctl Is Nothing Then Exit Do
        ctl.Delete
    Loop
    On Error GoTo 0

    ' 添加新菜单项
    Set ctl = cb.Controls.Add(Type:=msoControlButton, Temporary:=True)
    With ctl
        .Caption = "三级筛选功能填充单元格"
        .OnAction = "'" & ThisWorkbook.Name & "'!CascadeFillFromCell"
        .Tag = "CascadeFillFromCell"
        .BeginGroup = True
    End With
End Sub

Public Sub RemoveCascadeCellMenu()
    Dim cb As CommandBar
    Dim ctl As CommandBarControl

    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Sub
    Do
        Set ctl = cb.FindControl(Tag:="CascadeFillFromCell")
        If ctl Is Nothing Then Exit Do
        ctl.Delete
    Loop
End Sub

' ==========================================================================================
' 主入口 (Main Entry Point)
' ==========================================================================================

Public Sub CascadeFillFromCell()
    Dim target As Range
    Dim pt As POINTAPI

    ' 记录鼠标位置，用于弹出菜单定位
    On Error Resume Next
    If GetCursorPos(pt) <> 0 Then
        gClickX = pt.X
        gClickY = pt.Y
        gHasClickPos = True
    Else
        gHasClickPos = False
    End If
    
    Set target = Application.ActiveCell
    On Error GoTo 0
    If target Is Nothing Then Exit Sub

    ' 设置共享目标单元格 (供 ModuleCascadeFilter 使用)
    ModuleCascadeFilter.SetSharedTarget target

RestartAll:
    Dim wsData As Worksheet
    ' 调用向导（包含自动匹配逻辑）
    If Not PromptDataSheet(wsData) Then Exit Sub

    Dim numCell As Range
    Dim txtCell As Range
    Dim stepCell As Range

    Set numCell = gSetupNumCell
    Set txtCell = gSetupTxtCell
    Set stepCell = gSetupStepCell
    If numCell Is Nothing Then Exit Sub
    If txtCell Is Nothing Then Exit Sub
    If stepCell Is Nothing Then Exit Sub

    Dim gStart As Double, gEnd As Double

RetryNumericGroup:
    ' 1. 数值分组选择
    If Not ChooseNumericGroup(numCell, gStart, gEnd) Then
        Exit Sub
    End If

    gTxtColIndex = txtCell.Column
    gStepColIndex = stepCell.Column

    gStepChosenOk = False
    gStepChosenValue = ""
    gTextChosenFlag = False
    gTextChosen = ""

    gTextFormBack = False
    
    ' 2. 文本选择
    Call ChooseTextFromGroup(numCell, txtCell, gStart, gEnd)

    ' 处理返回上一步
    If gTextFormBack Then
        If Not gUseNumericGrouping Then
            GoTo RestartAll
        End If
    End If
End Sub

' ==========================================================================================
' 向导与自动匹配 (Wizard & Auto Match)
' ==========================================================================================

Private Function PromptDataSheet(ByRef wsData As Worksheet) As Boolean
    Dim uf As Object
    Dim matchedSheet As Worksheet

    gSetupOk = False
    Set gSetupSheet = Nothing
    Set gSetupNumCell = Nothing
    Set gSetupTxtCell = Nothing
    Set gSetupStepCell = Nothing

    ' --- 自动匹配逻辑 ---
    Set matchedSheet = AutoMatchSheet()
    
    If Not matchedSheet Is Nothing Then
        ' 匹配成功，直接设置全局变量
        ' frmCascadeSetup 的 UserForm_Initialize 会检测此变量并跳过 Step 1
        Set gSetupSheet = matchedSheet
    End If
    ' --------------------

    On Error GoTo ErrHandler
    Set uf = VBA.UserForms.Add("frmCascadeSetup")
    uf.Show vbModal

    If Not gSetupOk Then
        PromptDataSheet = False
        Exit Function
    End If

    If gSetupSheet Is Nothing Then
        PromptDataSheet = False
        Exit Function
    End If

    If gSetupNumCell Is Nothing Then
        PromptDataSheet = False
        Exit Function
    End If

    If gSetupTxtCell Is Nothing Then
        PromptDataSheet = False
        Exit Function
    End If

    If gSetupStepCell Is Nothing Then
        PromptDataSheet = False
        Exit Function
    End If

    Set wsData = gSetupSheet
    PromptDataSheet = True
    Exit Function

ErrHandler:
    MsgBox "未能打开设置窗口，请检查是否已创建名为 frmCascadeSetup 的UserForm。", vbExclamation
    PromptDataSheet = False
End Function

' 核心功能：根据当前列名自动匹配Sheet
Function AutoMatchSheet() As Worksheet
    Dim activeColName As String
    Dim ws As Worksheet
    Dim bestMatch As Worksheet
    Dim maxScore As Double
    Dim currentScore As Double
    Dim coreName As String
    Dim matchedName As String
    
    ' 使用增强的列名获取逻辑
    activeColName = GetActiveColumnHeader()
    
    If activeColName = "" Then
        ' 如果获取不到列名，直接返回，不弹窗（让用户手动选择）
        Exit Function
    End If
    
    ' 1. 清理列名（去除括号内容）
    activeColName = CleanString(activeColName)
    
    ' 2. 提取核心词（去除通用后缀）
    coreName = GetCoreName(activeColName)
    
    If Len(coreName) < 1 Then Exit Function ' 核心词太短，放弃
    
    maxScore = 0
    matchedName = ""
    
    ' Iterate ActiveWorkbook (User Data)
    For Each ws In ActiveWorkbook.Worksheets
        ' 简单的包含匹配：如果Sheet名包含核心词
        If InStr(1, ws.Name, coreName, vbTextCompare) > 0 Then
            ' 计算匹配分数
            ' 基础分：匹配度 (核心词长度 / Sheet名长度)
            currentScore = Len(coreName) / Len(ws.Name)
            
            ' 加分项：如果Sheet名直接包含清理后的列名
            If InStr(1, ws.Name, activeColName, vbTextCompare) > 0 Then
                currentScore = currentScore + 2.0
            End If
            
            ' 加分项：如果Sheet名包含"库"、"表"、"清单"等指示词，可能更像数据源
            If InStr(ws.Name, "库") > 0 Or InStr(ws.Name, "表") > 0 Then
                currentScore = currentScore + 0.5
            End If
            
            If currentScore > maxScore Then
                maxScore = currentScore
                Set bestMatch = ws
                matchedName = ws.Name
            End If
        End If
    Next ws
    
    If bestMatch Is Nothing Then
        ' 匹配失败，提示用户具体的调试信息
        MsgBox "未能根据列名自动匹配到数据源Sheet。" & vbCrLf & vbCrLf & _
               "识别到的当前列名: [" & activeColName & "]" & vbCrLf & _
               "提取的核心词: [" & coreName & "]" & vbCrLf & vbCrLf & _
               "请在接下来的窗口中手动选择包含数据的Sheet页。", vbInformation, "自动匹配失败"
    End If
    
    Set AutoMatchSheet = bestMatch
End Function

' 增强的列名获取逻辑：优先固定行号，最后才尝试 End(xlUp)
Function GetActiveColumnHeader() As String
    Dim c As Range
    Set c = Application.ActiveCell
    Dim val As String
    
    ' 1. ListObject (最高优先级，最准确)
    On Error Resume Next
    If Not c.ListObject Is Nothing Then
        val = c.ListObject.HeaderRowRange.Cells(1, c.Column - c.ListObject.Range.Column + 1).Value
        If IsValidHeader(val) Then
            GetActiveColumnHeader = val
            Exit Function
        End If
    End If
    On Error GoTo 0
    
    ' 2. 尝试固定标题行 (第3行) - 提升优先级！
    ' 很多标准模板固定在第3行
    val = Trim(CStr(c.EntireColumn.Cells(3, 1).Value))
    If IsValidHeader(val) Then
        GetActiveColumnHeader = val
        Exit Function
    End If
    
    ' 3. 尝试固定标题行 (第1行) - 提升优先级！
    val = Trim(CStr(c.EntireColumn.Cells(1, 1).Value))
    If IsValidHeader(val) Then
        GetActiveColumnHeader = val
        Exit Function
    End If
    
    ' 4. 尝试 CurrentRegion 第一行
    Dim cr As Range
    Set cr = c.CurrentRegion
    If cr.Rows.Count > 1 Then
        val = Trim(CStr(c.Worksheet.Cells(cr.Row, c.Column).Value))
        If IsValidHeader(val) Then
             GetActiveColumnHeader = val
             Exit Function
        End If
    End If
    
    ' 5. 兜底：End(xlUp) 查找数据块顶部 (适用于非常规表格)
    ' 只有当光标行号较大时才尝试，避免误判上方的数据
    If c.Row > 5 Then
        Dim upCell As Range
        ' 从当前单元格向上查找
        Set upCell = c.End(xlUp)
        
        ' 如果找到的单元格是干扰字符（如 /），继续向上找一次
        val = Trim(CStr(upCell.Value))
        If Not IsValidHeader(val) And upCell.Row > 1 Then
            Set upCell = upCell.End(xlUp)
            val = Trim(CStr(upCell.Value))
        End If
        
        If IsValidHeader(val) Then
            GetActiveColumnHeader = val
            Exit Function
        End If
    End If
    
    GetActiveColumnHeader = "" ' 实在找不到，返回空
End Function

' 验证是否为有效的标题（过滤空值、斜杠、纯符号、过长文本）
Function IsValidHeader(str As String) As Boolean
    Dim s As String
    s = Trim(str)
    
    If Len(s) = 0 Then
        IsValidHeader = False
        Exit Function
    End If
    
    ' 排除常见干扰符号
    If s = "/" Or s = "\" Or s = "-" Or s = "." Or s = "=" Then
        IsValidHeader = False
        Exit Function
    End If
    
    ' 标题通常不会太长，收紧到 25 以过滤长文本数据
    If Len(s) > 25 Then
        IsValidHeader = False
        Exit Function
    End If
    
    IsValidHeader = True
End Function

' 辅助功能：获取核心词（去除后缀）
Function GetCoreName(str As String) As String
    Dim suffixes As Variant
    Dim i As Long
    Dim temp As String
    
    temp = str
    
    ' 定义需要去除的后缀/中间词
    ' 注意：顺序很重要，长词在前
    suffixes = Array("处理要求", "装配要求", "处理", "装配", "要求", "规格", "明细", "列表", "清单", "信息", "数据", "管理", "库", "表")
    
    For i = LBound(suffixes) To UBound(suffixes)
        temp = Replace(temp, suffixes(i), "")
    Next i
    
    GetCoreName = Trim(temp)
End Function

' 辅助功能：清理字符串（去除括号）
Function CleanString(str As String) As String
    Dim result As String
    Dim p As Long
    
    result = str
    
    ' 去除 (xxx)
    p = InStr(result, "(")
    If p > 0 Then result = Left(result, p - 1)
    
    ' 去除 （xxx）
    p = InStr(result, "（")
    If p > 0 Then result = Left(result, p - 1)
    
    ' 去除 [xxx]
    p = InStr(result, "[")
    If p > 0 Then result = Left(result, p - 1)
    
    CleanString = Trim(result)
End Function

Public Function ColumnLetter(colIndex As Long) As String
    Dim n As Long
    Dim r As Long
    Dim s As String
    n = colIndex
    Do While n > 0
        r = (n - 1) Mod 26
        s = Chr$(65 + r) & s
        n = (n - 1) \ 26
    Loop
    ColumnLetter = s
End Function

Private Function ChooseNumericGroup(numCell As Range, ByRef gStart As Double, ByRef gEnd As Double) As Boolean
    ChooseNumericGroup = False
    If numCell Is Nothing Then Exit Function

    Dim ws As Worksheet
    Set ws = numCell.Worksheet

    Dim ur As Range
    On Error Resume Next
    Set ur = ws.UsedRange
    On Error GoTo 0
    If ur Is Nothing Then Exit Function

    Dim firstRow As Long, lastRow As Long, colIndex As Long
    firstRow = ur.Row
    lastRow = ur.Row + ur.Rows.Count - 1
    colIndex = numCell.Column

    Dim dataStartRow As Long
    dataStartRow = numCell.Row + 1
    If dataStartRow > lastRow Then Exit Function

    Dim mn As Double, mx As Double
    Dim hasNum As Boolean
    hasNum = False

    Dim r As Long
    For r = dataStartRow To lastRow
        Dim t As String
        t = Trim$(CStr(ws.Cells(r, colIndex).Value))
        If Len(t) > 0 Then
            If IsNumeric(t) Then
                Dim v As Double
                v = CDbl(t)
                If Not hasNum Then
                    mn = v: mx = v: hasNum = True
                Else
                    If v < mn Then mn = v
                    If v > mx Then mx = v
                End If
            End If
        End If
    Next r

    ' 如果该列没有任何数值，则视为“纯文本模式”，不做数值分组
    If Not hasNum Then
        gUseNumericGrouping = False
        gNumColSheet = ws.Name
        gNumColIndex = colIndex
        gNumColFirstDataRow = dataStartRow
        gNumColLastDataRow = lastRow

        gNumGroupStart = 0
        gNumGroupEnd = 0

        ChooseNumericGroup = True
        Exit Function
    End If

    Dim totalSpan As Double
    totalSpan = mx - mn + 1
    Dim stepv As Long
    stepv = Application.WorksheetFunction.RoundUp(totalSpan / 3, 0)
    If stepv <= 0 Then stepv = 1

    Dim baseStart As Long
    baseStart = stepv * Int((Fix(mn) - 1) / stepv) + 1

    Dim b1 As Long, e1 As Long, b2 As Long, e2 As Long, b3 As Long, e3 As Long
    b1 = baseStart: e1 = b1 + stepv - 1
    b2 = e1 + 1: e2 = b2 + stepv - 1
    b3 = e2 + 1: e3 = b3 + stepv - 1
    If e1 > Fix(mx) Then e1 = Fix(mx)
    If e2 > Fix(mx) Then e2 = Fix(mx)
    If e3 > Fix(mx) Then e3 = Fix(mx)

    gNumColSheet = ws.Name
    gNumColIndex = colIndex
    gNumColFirstDataRow = dataStartRow
    gNumColLastDataRow = lastRow

    gUseNumericGrouping = True
    Dim ans As Variant
    Dim idx As Long
    Dim msg As String

    msg = "检测到数值范围：" & CStr(mn) & " ~ " & CStr(mx) & vbCrLf & _
          "自动分为3段：" & vbCrLf & _
          "1：" & CStr(b1) & " - " & CStr(e1) & vbCrLf & _
          "2：" & CStr(b2) & " - " & CStr(e2) & vbCrLf & _
          "3：" & CStr(b3) & " - " & CStr(e3) & vbCrLf & _
          "请输入要使用的分组序号(1-3)，取消则退出。"

    ans = Application.InputBox(msg, "选择数值分组", Type:=1)
    If ans = False Then
        ChooseNumericGroup = False
        Exit Function
    End If

    On Error Resume Next
    idx = CLng(ans)
    On Error GoTo 0

    Select Case idx
        Case 1
            gStart = b1
            gEnd = e1
        Case 2
            gStart = b2
            gEnd = e2
        Case 3
            gStart = b3
            gEnd = e3
        Case Else
            ChooseNumericGroup = False
            Exit Function
    End Select

    gNumGroupStart = gStart
    gNumGroupEnd = gEnd

    ChooseNumericGroup = True
End Function

Private Function ChooseTextFromGroup(numCell As Range, txtCell As Range, gStart As Double, gEnd As Double) As String
    ChooseTextFromGroup = ""
    If txtCell Is Nothing Then Exit Function
    Dim ws As Worksheet
    If Not numCell Is Nothing Then
        Set ws = numCell.Worksheet
    Else
        Set ws = txtCell.Worksheet
    End If
    If Not txtCell.Worksheet Is ws Then Exit Function

    Dim ur As Range
    On Error Resume Next
    Set ur = ws.UsedRange
    On Error GoTo 0
    If ur Is Nothing Then Exit Function

    Dim firstRow As Long, lastRow As Long
    firstRow = ur.Row
    lastRow = ur.Row + ur.Rows.Count - 1

    Dim dataStartRow As Long
    If gUseNumericGrouping And Not numCell Is Nothing Then
        dataStartRow = numCell.Row + 1
    Else
        dataStartRow = txtCell.Row + 1
    End If
    If dataStartRow > lastRow Then Exit Function

    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim r As Long
    For r = dataStartRow To lastRow
        Dim useRow As Boolean
        useRow = True

        ' 数值模式下，根据分组范围过滤行；文本模式下不过滤
        If gUseNumericGrouping And Not numCell Is Nothing Then
            Dim tNum As String
            tNum = Trim$(CStr(ws.Cells(r, numCell.Column).Value))
            useRow = False
            If Len(tNum) > 0 And IsNumeric(tNum) Then
                Dim v As Double
                v = CDbl(tNum)
                If v >= gStart And v <= gEnd Then
                    useRow = True
                End If
            End If
        End If

        If useRow Then
            Dim tTxt As String
            tTxt = Trim$(CStr(ws.Cells(r, txtCell.Column).Value))
            If Len(tTxt) > 0 Then
                If Not d.Exists(tTxt) Then d.Add tTxt, 1
            End If
        End If
    Next r

    If d.Count = 0 Then Exit Function

    Dim n As Long
    n = d.Count
    Dim vals() As String
    ReDim vals(1 To n)
    Dim k As Variant
    Dim i As Long
    i = 0
    For Each k In d.Keys
        i = i + 1
        vals(i) = CStr(k)
    Next k

    gTextOptionCount = n
    ReDim gTextOptions(1 To n)
    For i = 1 To n
        gTextOptions(i) = vals(i)
    Next i

    gTextChosenFlag = False
    gTextChosen = ""
    gTextFormBack = False

    On Error GoTo ErrHandler
    Dim uf As Object
    Set uf = VBA.UserForms.Add("frmCascadeText")
    uf.Show vbModal

    If gTextFormBack Then
        ' 仅在数值分组模式下才允许返回重新选择分组
        If gUseNumericGrouping And Not numCell Is Nothing Then
            Dim tmpStart As Double
            Dim tmpEnd As Double
            If ChooseNumericGroup(numCell, tmpStart, tmpEnd) Then
                gStart = tmpStart
                gEnd = tmpEnd
                Call ChooseTextFromGroup(numCell, txtCell, gStart, gEnd)
            End If
        End If
        Exit Function
    End If

    If Not gTextChosenFlag Then
        ChooseTextFromGroup = ""
        Exit Function
    End If

    ChooseTextFromGroup = gTextChosen
    Exit Function

ErrHandler:
    MsgBox "未能打开文本选择窗口，请检查是否已创建名为 frmCascadeText 的UserForm。", vbExclamation
    ChooseTextFromGroup = ""
End Function

Public Sub BuildStepOptionsForText(textValue As String)
    Dim ws As Worksheet
    Set ws = GetNumColWorksheet()

    gStepOptionCount = 0
    Erase gStepOptions

    If ws Is Nothing Then Exit Sub
    If Len(textValue) = 0 Then Exit Sub

    Dim dataStartRow As Long
    Dim lastRow As Long
    dataStartRow = gNumColFirstDataRow
    lastRow = gNumColLastDataRow

    If dataStartRow <= 0 Or lastRow <= 0 Then Exit Sub
    If gTxtColIndex <= 0 Or gStepColIndex <= 0 Then Exit Sub

    Dim r As Long
    Dim countData As Long
    countData = 0

    For r = dataStartRow To lastRow
        Dim useRow As Boolean
        useRow = True

        ' 数值模式下，根据选择的分组范围过滤行；文本模式下不过滤
        If gUseNumericGrouping Then
            Dim tNum As String
            tNum = Trim$(CStr(ws.Cells(r, gNumColIndex).Value))
            useRow = False
            If Len(tNum) > 0 And IsNumeric(tNum) Then
                Dim v As Double
                v = CDbl(tNum)
                If v >= gNumGroupStart And v <= gNumGroupEnd Then
                    useRow = True
                End If
            End If
        End If

        If useRow Then
            Dim tTxt As String
            tTxt = Trim$(CStr(ws.Cells(r, gTxtColIndex).Value))
            If StrComp(tTxt, textValue, vbTextCompare) = 0 Then
                Dim sVal As String
                sVal = CStr(ws.Cells(r, gStepColIndex).Value)
                If Len(sVal) > 0 Then
                    countData = countData + 1
                    ReDim Preserve gStepOptions(1 To countData)
                    gStepOptions(countData) = sVal
                End If
            End If
        End If
    Next r

    gStepOptionCount = countData
End Sub

Public Function GetTextOptionCount() As Long
    GetTextOptionCount = gTextOptionCount
End Function

Public Function GetTextOption(index As Long) As String
    If index < 1 Or index > gTextOptionCount Then
        GetTextOption = ""
    Else
        GetTextOption = gTextOptions(index)
    End If
End Function

Public Sub ConfirmTextOption(index As Long)
    If index < 1 Or index > gTextOptionCount Then Exit Sub
    gTextChosen = gTextOptions(index)
    gTextChosenFlag = True
End Sub

Public Function GetStepOptionCount() As Long
    GetStepOptionCount = gStepOptionCount
End Function

Public Function GetStepOption(index As Long) As String
    If index < 1 Or index > gStepOptionCount Then
        GetStepOption = ""
    Else
        GetStepOption = gStepOptions(index)
    End If
End Function

Public Sub ConfirmTextStepSelection(textValue As String, stepValue As String)
    gTextChosen = textValue
    gTextChosenFlag = True
    gStepChosenValue = stepValue
    gStepChosenOk = True

    ModuleCascadeFilter.WriteValueAndProtect stepValue
End Sub

Public Function GetNumColWorksheet() As Worksheet
    Dim wb As Workbook
    If gNumColSheet = "" Then Exit Function
    If gSetupSheet Is Nothing Then Exit Function
    Set wb = gSetupSheet.Parent
    On Error Resume Next
    Set GetNumColWorksheet = wb.Worksheets(gNumColSheet)
    On Error GoTo 0
End Function
