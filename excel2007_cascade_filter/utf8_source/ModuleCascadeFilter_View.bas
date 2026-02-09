Option Explicit

Dim gRibbon As IRibbonUI
Dim gNumGroups As Long
Private gSharedTargetCell As Range

Public Sub SetSharedTarget(r As Range)
    Set gSharedTargetCell = r
End Sub

Public Function GetSharedTarget() As Range
    Set GetSharedTarget = gSharedTargetCell
End Function

Public Sub OnRibbonLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

Public Sub CascadeAction(control As IRibbonControl)
    Dim t As String
    t = CStr(control.Tag)
    Select Case t
        Case "CMD|SELECT"
            SelectCascadeColumn control
        Case "CMD|CLEAR"
            FilterClear control
        Case Else
            ' no-op, other buttons still use their dedicated handlers
    End Select
End Sub

Public Sub SelectCascadeColumn(control As IRibbonControl)
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox("Select the column range including header", Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count <> 1 Then Exit Sub
    Dim nm As name
    On Error Resume Next
    ThisWorkbook.Names("CascadeColumnRange").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add name:="CascadeColumnRange", RefersTo:=rng
    If Not gRibbon Is Nothing Then
        On Error Resume Next
        gRibbon.Invalidate
        gRibbon.InvalidateControl "dmCascade"
        On Error GoTo 0
    End If
End Sub

Public Sub SelectCascadeColumnAuto(control As IRibbonControl)
    On Error GoTo ErrHandler
    Dim rng As Range
    Set rng = DetectSelectedColumnRange()
    If rng Is Nothing Then
        MsgBox "未能从当前选择中识别出有效的数据列，请先选中目标列。", vbExclamation
        Exit Sub
    End If
    Dim nm As name
    On Error Resume Next
    ThisWorkbook.Names("CascadeColumnRange").Delete
    On Error GoTo ErrHandler
    ThisWorkbook.Names.Add name:="CascadeColumnRange", RefersTo:=rng
    If Not gRibbon Is Nothing Then
        On Error Resume Next
        gRibbon.Invalidate
        gRibbon.InvalidateControl "dmCascade"
        On Error GoTo ErrHandler
    End If
    Exit Sub

ErrHandler:
    MsgBox "自动识别当前列时发生错误：" & Err.Description, vbExclamation
End Sub

Public Sub GetMenuContent(control As IRibbonControl, ByRef returnedVal)
    returnedVal = BuildMenuXml()
End Sub

Private Function BuildMenuXml() As String

    Dim s As String
    s = "<menu xmlns='http://schemas.microsoft.com/office/2006/01/customui'>"
    s = s & "<button id='btnSelectCol' label='选择列' onAction='CascadeAction' tag='CMD|SELECT'/>"
    s = s & "<button id='btnSelectColAuto' label='自动识别当前列(含列头)' onAction='SelectCascadeColumnAuto'/>"
    If Not HasCascadeRange() Then
        s = s & "<button id='tip' label='No column selected' enabled='false'/>"
        s = s & "</menu>"
        BuildMenuXml = s
        Exit Function
    End If
    Dim dataRng As Range
    Set dataRng = GetDataRange(GetCascadeRange())
    If dataRng Is Nothing Then
    s = s & "<button id='tip2' label='Invalid data range' enabled='false'/>"
    s = s & "</menu>"
    BuildMenuXml = s
    Exit Function
    End If
    s = s & "<button id='btnClear' label='清除筛选' onAction='CascadeAction' tag='CMD|CLEAR'/>"
    s = s & "<button id='btnSetTarget' label='选择目标单元格' onAction='SetCascadeTargetCell'/>"
    s = s & "<button id='btnFillTarget' label='将当前单元格写入目标' onAction='FillCascadeTargetCell'/>"
    s = s & "<button id='btnTargetTip' label='" & XmlEscape(TargetCellLabel()) & "' enabled='false'/>"
    s = s & "<menu id='menuCfg' label='设置分组'>"
    s = s & "<button id='cfg_num3' label='数值列自动分3段' onAction='SetGroupNumericAuto3'/>"
    s = s & "<button id='cfg_numN' label='数值列按N段(输入)' onAction='SetGroupNumericAutoN'/>"
    s = s & "<button id='cfg_numCustom' label='数值列自定义区间' onAction='SetGroupNumericCustom'/>"
    s = s & "<button id='cfg_txtAuto' label='文本列按值分组(自动)' onAction='SetGroupTextValueAuto'/>"
    s = s & "<button id='cfg_txtN' label='文本列按N段(位置)' onAction='SetGroupTextPosN'/>"
    s = s & "<button id='cfg_tip' label='当前：" & XmlEscape(ModeLabel()) & "' enabled='false'/>"
    s = s & "</menu>"
    Dim isNum As Boolean
    isNum = IsNumericColumn(dataRng)
    If isNum Then
        Dim mode As String
        Dim param As String
        mode = CleanStr(GetGroupingMode())
        param = CleanStr(GetGroupingParams())
        If InStr(1, mode, "NUM_AUTO_N", vbTextCompare) > 0 Then
            If gNumGroups = 0 Then
                If Len(param) > 0 And IsNumeric(val(param)) Then
                    gNumGroups = CLng(val(param))
                End If
            End If
        End If
    If InStr(1, mode, "NUM_CUSTOM", vbTextCompare) > 0 Then
            s = s & BuildNumericCustomMenus(dataRng, param)
        Else
            s = s & BuildNumericAutoMenus(dataRng, EffectiveNumericN())
        End If
    Else
        Dim modeT As String
        Dim paramT As String
        modeT = CleanStr(GetGroupingMode())
        paramT = CleanStr(GetGroupingParams())
        If modeT = "" Or Left$(modeT, 3) = "NUM" Then
            modeT = "TEXT_VALUE_AUTO": paramT = ""
        End If
        If InStr(1, modeT, "TEXT_VALUE_AUTO", vbTextCompare) > 0 Then
            s = s & BuildTextValueMenus(dataRng)
        Else
            Dim nt As Long
            nt = CLng(IIf(Len(paramT) = 0, 3, val(paramT)))
            s = s & BuildTextPosMenus(dataRng, nt)
        End If
    End If
    s = s & "</menu>"
    BuildMenuXml = s
End Function

Private Function GroupMenuNumeric(id As String, b As Long, e As Long, dataRng As Range) As String
    Dim s As String
    s = "<menu id='" & id & "' label='" & CStr(b) & "-" & CStr(e) & "'>"
    s = s & "<button id='" & id & "_all' label='显示该组' onAction='FilterGroup' tag='N|" & CStr(b) & "|" & CStr(e) & "'/>"
    s = s & "<menu id='" & id & "_vals' label='具体值'>"
    Dim c As Range
    For Each c In dataRng
        If Len(CStr(c.Value)) > 0 Then
            If IsNumeric(c.Value) Then
                Dim v As Double
                v = CDbl(c.Value)
                If v >= b And v <= e Then
                    s = s & "<button id='" & id & "_v_" & Replace(CStr(v), ".", "_") & "' label='" & CStr(v) & "' onAction='FilterValue' tag='" & CStr(v) & "'/>"
                End If
            End If
        End If
    Next c
    s = s & "</menu>"
    s = s & "</menu>"
    GroupMenuNumeric = s
End Function

Private Function GroupMenuText(id As String, bpos As Long, epos As Long, dataRng As Range) As String
    Dim s As String
    s = s & "<menu id='" & id & "' label='" & CStr(bpos) & "-" & CStr(epos) & "（按位置）'>"
    s = s & "<button id='" & id & "_all' label='显示该组' onAction='FilterGroup' tag='T|" & CStr(bpos) & "|" & CStr(epos) & "'/>"
    s = s & "<menu id='" & id & "_vals' label='具体值'>"
    Dim i As Long
    For i = bpos To epos
        Dim v As String
        v = CStr(dataRng.cells(i, 1).Value)
        If Len(v) > 0 Then
            s = s & "<button id='" & id & "_v_" & i & "' label='" & XmlEscape(v) & "' onAction='FilterValue' tag='" & XmlEscape(v) & "'/>"
        End If
    Next i
    s = s & "</menu>"
    s = s & "</menu>"
    GroupMenuText = s
End Function

Private Function XmlEscape(t As String) As String
    Dim r As String
    r = Replace(t, "&", "&amp;")
    r = Replace(r, "<", "&lt;")
    r = Replace(r, ">", "&gt;")
    r = Replace(r, Chr(34), "&quot;")
    XmlEscape = r
End Function

Private Function XmlUnescape(t As String) As String
    Dim r As String
    r = Replace(t, "&quot;", Chr(34))
    r = Replace(r, "&gt;", ">")
    r = Replace(r, "&lt;", "<")
    r = Replace(r, "&amp;", "&")
    XmlUnescape = r
End Function

Private Function TargetCellLabel() As String
    On Error GoTo ErrHandler
    If gSharedTargetCell Is Nothing Then
        TargetCellLabel = "目标单元格：未设置"
    Else
        TargetCellLabel = "目标单元格：" & gSharedTargetCell.Worksheet.name & "!" & gSharedTargetCell.Address(False, False)
    End If
    Exit Function
ErrHandler:
    Set gSharedTargetCell = Nothing
    TargetCellLabel = "目标单元格：未设置"
End Function

Private Function CleanStr(ByVal s As Variant) As String
    Dim t As String
    t = Trim$(CStr(s))
    If Len(t) = 0 Then
        CleanStr = ""
        Exit Function
    End If
    If Left$(t, 1) = "=" Then t = Trim$(Mid$(t, 2))
    If Left$(t, 1) = "'" Then t = Mid$(t, 2)
    If Left$(t, 1) = Chr(34) And Right$(t, 1) = Chr(34) Then t = Mid$(t, 2, Len(t) - 2)
    Dim q1 As Long, q2 As Long
    q1 = InStr(1, t, Chr(34))
    If q1 > 0 Then
        q2 = InStr(q1 + 1, t, Chr(34))
        If q2 > q1 Then t = Mid$(t, q1 + 1, q2 - q1 - 1)
    End If
    CleanStr = t
End Function

Private Function EffectiveNumericN() As Long
    Dim p As String
    p = CleanStr(GetGroupingParams())
    Dim n As Long
    If gNumGroups > 0 Then
        n = gNumGroups
    ElseIf Len(p) > 0 And IsNumeric(val(p)) Then
        n = CLng(val(p))
    Else
        n = 3
    End If
    If n < 1 Then n = 1
    If n > 50 Then n = 50
    EffectiveNumericN = n
End Function

Private Function ChunkEnd(total As Long, chunkIndex As Long) As Long
    Dim chunk As Long
    chunk = Application.WorksheetFunction.RoundUp(total / 3, 0)
    Dim e As Long
    e = chunk * chunkIndex
    If e > total Then e = total
    ChunkEnd = e
End Function

Private Function HasCascadeRange() As Boolean
    On Error Resume Next
    Dim nm As name
    Set nm = ThisWorkbook.Names("CascadeColumnRange")
    HasCascadeRange = Not nm Is Nothing
End Function

Public Function GetCascadeRange() As Range
    Dim nm As name
    Dim r As Range
    On Error Resume Next
    Set nm = ThisWorkbook.Names("CascadeColumnRange")
    If nm Is Nothing Then
        Set GetCascadeRange = Nothing
        Exit Function
    End If
    Set r = Nothing
    Set r = Range(nm.RefersTo)
    If Err.Number <> 0 Then
        Err.Clear
        Set GetCascadeRange = Nothing
    Else
        Set GetCascadeRange = r
    End If
    On Error GoTo 0
End Function

Private Function DetectSelectedColumnRange() As Range
    Dim sel As Range
    On Error Resume Next
    Set sel = Application.Selection
    On Error GoTo Fail
    If sel Is Nothing Then GoTo Fail
    If sel.Columns.Count <> 1 Then GoTo Fail
    Dim ws As Worksheet
    Set ws = sel.Worksheet
    Dim col As Long
    col = sel.Column
    Dim sRow As Long
    Dim r As Long
    Dim lastRow As Long
    lastRow = ws.cells(ws.Rows.Count, col).End(xlUp).Row
    If lastRow = 1 And Len(Trim$(CStr(ws.cells(1, col).Value))) = 0 Then GoTo Fail
    For r = 1 To lastRow
        If Len(Trim$(CStr(ws.cells(r, col).Value))) > 0 Then
            sRow = r
            Exit For
        End If
    Next r
    If sRow = 0 Then GoTo Fail
    Dim endRow As Long
    endRow = sRow
    Dim emptyCount As Long
    emptyCount = 0
    Dim limitRow As Long
    limitRow = lastRow + 2
    If limitRow > ws.Rows.Count Then limitRow = ws.Rows.Count
    For r = sRow + 1 To limitRow
        Dim t As String
        t = Trim$(CStr(ws.cells(r, col).Value))
        If Len(t) = 0 Then
            emptyCount = emptyCount + 1
            If emptyCount >= 2 Then Exit For
        Else
            emptyCount = 0
            endRow = r
        End If
    Next r
    Set DetectSelectedColumnRange = ws.Range(ws.cells(sRow, col), ws.cells(endRow, col))
    Exit Function

Fail:
    Set DetectSelectedColumnRange = Nothing
End Function

Private Function GetDataRange(selRng As Range) As Range
    If selRng Is Nothing Then Exit Function
    If selRng.Rows.Count < 2 Then
        Set GetDataRange = Nothing
        Exit Function
    End If
    Dim r As Range
    On Error Resume Next
    Set r = selRng.Offset(1, 0).Resize(selRng.Rows.Count - 1, 1)
    If Err.Number <> 0 Then
        Err.Clear
        Set GetDataRange = Nothing
    Else
        Set GetDataRange = r
    End If
    On Error GoTo 0
End Function

Private Function IsNumericColumn(dataRng As Range) As Boolean
    Dim cnt As Long, num As Long
    Dim c As Range
    For Each c In dataRng
        If Len(CStr(c.Value)) > 0 Then
            cnt = cnt + 1
            If IsNumeric(c.Value) Then num = num + 1
        End If
        If cnt >= 50 Then Exit For
    Next c
    If cnt = 0 Then
        IsNumericColumn = False
    Else
        IsNumericColumn = (num >= cnt / 2)
    End If
End Function

Public Sub FilterClear(control As IRibbonControl)
    Dim rng As Range
    Set rng = GetCascadeRange()
    If rng Is Nothing Then Exit Sub
    Dim ws As Worksheet
    Set ws = rng.Worksheet
    On Error Resume Next
    If ws.AutoFilterMode Then ws.ShowAllData
    On Error GoTo 0
End Sub

Public Sub FilterGroup(control As IRibbonControl)
    Dim parts() As String
    parts = Split(control.Tag, "|")
    If UBound(parts) <> 2 Then Exit Sub
    Dim typ As String
    typ = parts(0)
    Dim a As Long, b As Long
    a = CLng(parts(1))
    b = CLng(parts(2))
    Dim rng As Range
    Set rng = GetCascadeRange()
    If rng Is Nothing Then Exit Sub
    Dim ws As Worksheet
    Set ws = rng.Worksheet
    Dim lo As ListObject
    On Error Resume Next
    Set lo = rng.ListObject
    On Error GoTo 0
    Dim fr As Range
    If Not lo Is Nothing Then
        Set fr = lo.Range
    Else
        Set fr = rng.cells(1, 1).CurrentRegion
    End If
    Dim fieldIndex As Long
    fieldIndex = rng.Column - fr.Columns(1).Column + 1
    On Error Resume Next
    If Not lo Is Nothing Then
        If lo.AutoFilter Is Nothing Then
            fr.AutoFilter
        End If
    Else
        If Not ws.AutoFilterMode Then
            fr.AutoFilter
        End If
    End If
    On Error GoTo 0
    If typ = "N" Then
        Dim dataRng As Range
        Set dataRng = GetDataRange(rng)
        Dim d As Object
        Set d = CreateObject("Scripting.Dictionary")
        Dim c As Range, v As Double, sVal As String
        For Each c In dataRng
            sVal = CStr(c.Value)
            If Len(sVal) > 0 Then
                If IsNumeric(c.Value) Then
                    v = CDbl(c.Value)
                    If v >= a And v <= b Then
                        If Not d.Exists(sVal) Then d.Add sVal, 1
                    End If
                End If
            End If
        Next c
        If d.Count > 0 Then
            Dim arrN() As Variant
            ReDim arrN(1 To d.Count)
            Dim k As Variant, idx As Long
            idx = 0
            For Each k In d.Keys
                idx = idx + 1
                arrN(idx) = k
            Next k
            On Error Resume Next
            fr.AutoFilter Field:=fieldIndex, Criteria1:=arrN, Operator:=xlFilterValues
            If Err.Number <> 0 Then
                Err.Clear
                fr.AutoFilter Field:=fieldIndex, Criteria1:=arrN
            End If
            On Error GoTo 0
        Else
            On Error Resume Next
            fr.AutoFilter Field:=fieldIndex, Criteria1:=">=" & CStr(a), Operator:=xlAnd, Criteria2:="<=" & CStr(b)
            On Error GoTo 0
        End If
    Else
        Set dataRng = GetDataRange(rng)
        Dim i As Long, n As Long
        n = b - a + 1
        If n < 1 Then n = 1
        Dim dT As Object
        Set dT = CreateObject("Scripting.Dictionary")
        For i = 1 To n
            Dim tv As String
            tv = CStr(dataRng.cells(a + i - 1, 1).Value)
            If Len(tv) > 0 Then
                If Not dT.Exists(tv) Then dT.Add tv, 1
            End If
        Next i
        If dT.Count > 0 Then
            Dim arrT() As Variant
            ReDim arrT(1 To dT.Count)
            Dim kT As Variant, idxT As Long
            idxT = 0
            For Each kT In dT.Keys
                idxT = idxT + 1
                arrT(idxT) = kT
            Next kT
            On Error Resume Next
            fr.AutoFilter Field:=fieldIndex, Criteria1:=arrT, Operator:=xlFilterValues
            If Err.Number <> 0 Then
                Err.Clear
                fr.AutoFilter Field:=fieldIndex, Criteria1:=arrT
            End If
            On Error GoTo 0
        Else
            On Error Resume Next
            fr.AutoFilter Field:=fieldIndex, Criteria1:="__NO_MATCH__"
            On Error GoTo 0
        End If
    End If
End Sub

Public Sub FilterValue(control As IRibbonControl)
    Dim rng As Range
    Set rng = GetCascadeRange()
    If rng Is Nothing Then Exit Sub
    Dim ws As Worksheet
    Set ws = rng.Worksheet
    Dim lo As ListObject
    On Error Resume Next
    Set lo = rng.ListObject
    On Error GoTo 0
    Dim fr As Range
    If Not lo Is Nothing Then
        Set fr = lo.Range
    Else
        Set fr = rng.cells(1, 1).CurrentRegion
    End If
    Dim fieldIndex As Long
    fieldIndex = rng.Column - fr.Columns(1).Column + 1
    Dim dataRng As Range
    Set dataRng = GetDataRange(rng)
    Dim isNum As Boolean
    isNum = IsNumericColumn(dataRng)
    On Error Resume Next
    If Not lo Is Nothing Then
        If lo.AutoFilter Is Nothing Then
            fr.AutoFilter
        End If
    Else
        If Not ws.AutoFilterMode Then
            fr.AutoFilter
        End If
    End If
    On Error GoTo 0
    On Error Resume Next
    If isNum Then
        fr.AutoFilter Field:=fieldIndex, Criteria1:=CStr(control.Tag), Operator:=xlFilterValues
        If Err.Number <> 0 Then
            Err.Clear
            fr.AutoFilter Field:=fieldIndex, Criteria1:=CStr(control.Tag)
        End If
    Else
        Dim valText As String
        valText = Trim$(XmlUnescape(CStr(control.Tag)))
        fr.AutoFilter Field:=fieldIndex, Criteria1:="=" & valText
    End If
    On Error GoTo 0
End Sub

Public Sub SetCascadeTargetCell(control As IRibbonControl)
    On Error GoTo ErrHandler
    Dim c As Range
    Set c = Application.activeCell
    If c Is Nothing Then Exit Sub
    Set gSharedTargetCell = c
    If Not gRibbon Is Nothing Then
        On Error Resume Next
        gRibbon.Invalidate
        gRibbon.InvalidateControl "dmCascade"
        On Error GoTo ErrHandler
    End If
    Exit Sub
ErrHandler:
    Set gSharedTargetCell = Nothing
End Sub

Public Sub WriteValueAndProtect(val As Variant)
    Dim c As Range
    Set c = GetSharedTarget()
    If c Is Nothing Then Exit Sub
    
    Dim ws As Worksheet
    Set ws = c.Worksheet
    
    ' 0. Check initial protection state
    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    
    ' 1. Unprotect if needed
    If wasProtected Then
        On Error Resume Next
        ws.Unprotect
        If Err.Number <> 0 Then
            MsgBox "目标工作表受保护且无法撤销保护，无法写入。", vbExclamation
            Exit Sub
        End If
        On Error GoTo 0
    End If
    
    ' 2. Write & Apply Validation
    On Error Resume Next
    c.Value = val
    
    ' 设置背景颜色
    c.Interior.Color = RGB(255, 192, 0)
    If c.MergeCells Then
        c.MergeArea.Interior.Color = RGB(255, 192, 0)
    End If
    
    ' Unlock cell (so it works even if sheet is protected later)
    c.Locked = False
    If c.MergeCells Then
        c.MergeArea.Locked = False
    End If
    
    ' Add Data Validation (Soft Protection)
    With c.Validation
        .Delete
        .Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, Operator:= _
        xlBetween, Formula1:="=FALSE"
        .IgnoreBlank = True
        .InCellDropdown = False
        .InputTitle = ""
        .ErrorTitle = "受限单元格"
        .ErrorMessage = "此单元格内容由向导生成，禁止直接修改。" & vbCrLf & "如需清除内容，请按 Delete 键。"
        .ShowInput = False
        .ShowError = True
    End With
    
    If Err.Number <> 0 Then
        ' Ignore validation errors
        Err.Clear
    End If
    On Error GoTo 0
    
    ' 3. Restore Protection ONLY if it was originally protected
    If wasProtected Then
        On Error Resume Next
        ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, _
                   AllowFormattingCells:=True, AllowFormattingColumns:=True, _
                   AllowFormattingRows:=True, AllowSorting:=True, AllowFiltering:=True
        ws.EnableSelection = xlNoRestrictions
        On Error GoTo 0
    End If
End Sub

Public Sub FillCascadeTargetCell(control As IRibbonControl)
    On Error GoTo ErrHandler
    If gSharedTargetCell Is Nothing Then
        MsgBox "请先在目标工作表选择单元格并点击‘选择目标单元格’。", vbExclamation
        Exit Sub
    End If
    Dim src As Range
    Set src = Application.activeCell
    If src Is Nothing Then Exit Sub
    
    Call WriteValueAndProtect(src.Value)
    
    Exit Sub
ErrHandler:
    MsgBox "无法写入目标单元格，请确认单元格未被保护或合并。", vbExclamation
End Sub

Private Function GetGroupingMode() As String
    On Error Resume Next
    Dim nm As name
    Set nm = ThisWorkbook.Names("CascadeGroupingMode")
    If nm Is Nothing Then
        GetGroupingMode = ""
        Exit Function
    End If
    Dim v As Variant
    v = Evaluate(nm.name)
    If Not IsError(v) And Len(CStr(v)) > 0 Then
        GetGroupingMode = CleanStr(v)
        Exit Function
    End If
    v = Evaluate(nm.RefersTo)
    If Not IsError(v) And Len(CStr(v)) > 0 Then
        GetGroupingMode = CleanStr(v)
        Exit Function
    End If
    Dim rt As String
    rt = CStr(nm.RefersTo)
    Dim p1 As Long, p2 As Long
    p1 = InStr(1, rt, Chr(34))
    p2 = InStr(p1 + 1, rt, Chr(34))
    If p1 > 0 And p2 > p1 Then
        GetGroupingMode = CleanStr(Mid$(rt, p1 + 1, p2 - p1 - 1))
    Else
        GetGroupingMode = ""
    End If
End Function

Private Function GetGroupingParams() As String
    On Error Resume Next
    Dim nm As name
    Set nm = ThisWorkbook.Names("CascadeGroupingParams")
    If nm Is Nothing Then
        GetGroupingParams = ""
        Exit Function
    End If
    Dim v As Variant
    v = Evaluate(nm.name)
    If Not IsError(v) And Len(CStr(v)) > 0 Then
        GetGroupingParams = CleanStr(v)
        Exit Function
    End If
    v = Evaluate(nm.RefersTo)
    If Not IsError(v) And Len(CStr(v)) > 0 Then
        GetGroupingParams = CleanStr(v)
        Exit Function
    End If
    Dim rt As String
    rt = CStr(nm.RefersTo)
    Dim p1 As Long, p2 As Long
    p1 = InStr(1, rt, Chr(34))
    p2 = InStr(p1 + 1, rt, Chr(34))
    If p1 > 0 And p2 > p1 Then
        GetGroupingParams = CleanStr(Mid$(rt, p1 + 1, p2 - p1 - 1))
    Else
        GetGroupingParams = ""
    End If
End Function

Private Sub SetGrouping(mode As String, params As String)
    On Error Resume Next
    ThisWorkbook.Names("CascadeGroupingMode").Delete
    ThisWorkbook.Names("CascadeGroupingParams").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add name:="CascadeGroupingMode", RefersTo:="=""" & mode & """"
    ThisWorkbook.Names.Add name:="CascadeGroupingParams", RefersTo:="=""" & params & """"
    If Not gRibbon Is Nothing Then
        On Error Resume Next
        gRibbon.Invalidate
        gRibbon.InvalidateControl "dmCascade"
        On Error GoTo 0
    End If
End Sub

Public Function ModeLabel() As String
    Dim m As String, p As String
    m = CleanStr(GetGroupingMode())
    p = CleanStr(GetGroupingParams())
    If InStr(1, m, "NUM_CUSTOM", vbTextCompare) > 0 Then
        ModeLabel = "数值列自定义区间"
    ElseIf InStr(1, m, "TEXT_POS_N", vbTextCompare) > 0 Then
        ModeLabel = "文本列按N段(位置)(N=" & IIf(Len(p) = 0, "3", p) & ")"
    ElseIf InStr(1, m, "TEXT_VALUE_AUTO", vbTextCompare) > 0 Then
        ModeLabel = "文本列按值分组(自动)"
    Else
        ModeLabel = "数值列自动N段(N=" & CStr(EffectiveNumericN()) & ")"
    End If
End Function

Public Sub SetGroupNumericAuto3(control As IRibbonControl)
    gNumGroups = 3
    SetGrouping "NUM_AUTO_N", "3"
End Sub

Public Sub SetGroupNumericAutoN(control As IRibbonControl)
    Dim v As Variant
    v = Application.InputBox("Enter group count N (>=1)", Type:=1)
    If v = False Then Exit Sub
    Dim n As Long
    n = CLng(v)
    If n < 1 Then n = 1
    If n > 50 Then n = 50
    gNumGroups = n
    SetGrouping "NUM_AUTO_N", CStr(n)
End Sub


Public Sub SetGroupNumericCustom(control As IRibbonControl)
    Dim s As String
    s = CStr(Application.InputBox("Enter ranges (e.g.: 1-30;31-60;61-90)", Type:=2))
    If s = "False" Then Exit Sub
    gNumGroups = 0
    SetGrouping "NUM_CUSTOM", s
End Sub

Public Sub SetGroupTextPosN(control As IRibbonControl)
    Dim v As Variant
    v = Application.InputBox("Enter group count N (>=1)", Type:=1)
    If v = False Then Exit Sub
    Dim n As Long
    n = CLng(v)
    If n < 1 Then n = 1
    If n > 50 Then n = 50
    gNumGroups = 0
    SetGrouping "TEXT_POS_N", CStr(n)
End Sub

Public Sub SetGroupTextValueAuto(control As IRibbonControl)
    gNumGroups = 0
    SetGrouping "TEXT_VALUE_AUTO", ""
End Sub

Private Function BuildNumericAutoMenus(dataRng As Range, n As Long) As String
    If n < 1 Then n = 1
    Dim mn As Double, mx As Double, hasAny As Boolean
    Call GetNumericMinMax(dataRng, mn, mx, hasAny)
    If Not hasAny Then
        BuildNumericAutoMenus = ""
        Exit Function
    End If
    Dim span As Double
    span = mx - mn + 1
    Dim stepv As Long
    stepv = Application.WorksheetFunction.RoundUp(span / n, 0)
    Dim baseStart As Long
    baseStart = stepv * Int((Fix(mn) - 1) / stepv) + 1
    Dim i As Long
    Dim s As String
    For i = 1 To n
        Dim b As Long, e As Long
        b = baseStart + stepv * (i - 1)
        e = b + stepv - 1
        If e > Fix(mx) Then e = Fix(mx)
        If b > e Then b = e
        s = s & GroupMenuNumeric("grp" & CStr(i), b, e, dataRng)
        If e >= Fix(mx) Then Exit For
    Next i
    BuildNumericAutoMenus = s
End Function

Private Sub GetNumericMinMax(dataRng As Range, ByRef mn As Double, ByRef mx As Double, ByRef hasAny As Boolean)
    Dim c As Range, v As Double
    hasAny = False
    mn = 0: mx = 0
    For Each c In dataRng
        If Len(CStr(c.Value)) > 0 And IsNumeric(c.Value) Then
            v = CDbl(c.Value)
            If Not hasAny Then
                mn = v: mx = v: hasAny = True
            Else
                If v < mn Then mn = v
                If v > mx Then mx = v
            End If
        End If
    Next c
End Sub

Private Function BuildNumericCustomMenus(dataRng As Range, param As String) As String
    Dim s As String
    Dim parts() As String
    parts = Split(param, ";")
    Dim i As Long, idx As Long
    idx = 0
    For i = LBound(parts) To UBound(parts)
        Dim rngDef As String
        rngDef = Trim(parts(i))
        If Len(rngDef) = 0 Then GoTo NextPart
        Dim ab() As String
        ab = Split(rngDef, "-")
        If UBound(ab) <> 1 Then GoTo NextPart
        Dim b As Long, e As Long
        If IsNumeric(ab(0)) And IsNumeric(ab(1)) Then
            b = CLng(val(ab(0)))
            e = CLng(val(ab(1)))
            If b > e Then
                Dim t As Long: t = b: b = e: e = t
            End If
            idx = idx + 1
            s = s & GroupMenuNumeric("cust" & CStr(idx), b, e, dataRng)
        End If
NextPart:
    Next i
    BuildNumericCustomMenus = s
End Function

Private Function BuildTextPosMenus(dataRng As Range, n As Long) As String
    If n < 1 Then n = 1
    Dim total As Long
    total = dataRng.Rows.Count
    Dim stepv As Long
    stepv = Application.WorksheetFunction.RoundUp(total / n, 0)
    Dim s As String
    Dim i As Long
    For i = 1 To n
        Dim bpos As Long, epos As Long
        bpos = 1 + stepv * (i - 1)
        epos = stepv * i
        If epos > total Then epos = total
        If bpos > epos Then bpos = epos
        s = s & GroupMenuText("grp" & CStr(i), bpos, epos, dataRng)
        If epos >= total Then Exit For
    Next i
    BuildTextPosMenus = s
End Function

Private Function BuildTextValueMenus(dataRng As Range) As String
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim c As Range, v As String
    For Each c In dataRng
        v = CStr(c.Value)
        If Len(v) > 0 Then
            If Not d.Exists(v) Then d.Add v, 1
        End If
    Next c
    Dim s As String
    Dim k As Variant
    For Each k In d.Keys
        s = s & "<button id='txt_val_" & XmlEscape(CStr(k)) & "' label='" & XmlEscape(CStr(k)) & "' onAction='FilterValue' tag='" & XmlEscape(CStr(k)) & "'/>"
    Next k
    BuildTextValueMenus = s
End Function



