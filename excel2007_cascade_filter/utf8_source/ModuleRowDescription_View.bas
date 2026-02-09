Attribute VB_Name = "ModuleRowDescription"
Option Explicit

Public Sub GenerateRowDescriptionsForSheet(Optional control As Object)
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    ' 1. 创建汇总 Sheet
    Dim wsOut As Worksheet
    Set wsOut = CreateOutputSheet(wb, "行描述汇总")
    wsOut.Cells(1, 1).Value = "行描述汇总"
    
    Dim outRow As Long
    outRow = 2
    
    Dim processedCount As Long
    processedCount = 0
    
    ' --- 修改部分：确定遍历起始位置 ---
    Dim startSheetIndex As Long
    startSheetIndex = 1 ' 默认从第1个开始
    
    Dim wsMarker As Worksheet
    Set wsMarker = Nothing
    
    Dim tempWs As Worksheet
    ' 遍历查找第一个包含“标记”的Sheet
    For Each tempWs In wb.Worksheets
        If InStr(1, tempWs.Name, "标记", vbTextCompare) > 0 Then
            Set wsMarker = tempWs
            Exit For
        End If
    Next tempWs
    
    If Not wsMarker Is Nothing Then
        ' 找到了标记页，从该页开始（包含该页）
        startSheetIndex = wsMarker.Index
    Else
        ' 没找到，提示用户
        MsgBox "未找到名称包含“标记”的工作表，无法确定起始位置。", vbExclamation
        Exit Sub
    End If
    ' --------------------------------
    
    Dim i As Long
    Dim ws As Worksheet
    
    ' 2. 遍历指定范围的 Sheet
    If startSheetIndex <= wb.Worksheets.Count Then
        For i = startSheetIndex To wb.Worksheets.Count
            Set ws = wb.Worksheets(i)
            
            ' 跳过输出表本身 (防止递归处理生成的汇总表)
            If ws.Name <> wsOut.Name And Not ws.Name Like "行描述汇总*" Then
                Dim headerRow As Long, dataStartRow As Long
                Dim firstCol As Long, lastCol As Long, seqCol As Long
                
                ' 3. 检测是否包含有效数据（序号列）
                If DetectDataRegion(ws, headerRow, dataStartRow, firstCol, lastCol, seqCol) Then
                    
                    ' 记录当前起始行，以便后续判断是否有内容写入
                    Dim startOutRow As Long
                    startOutRow = outRow
                    
                    ' 4. 写入 Sheet 标题
                    With wsOut.Cells(outRow, 1)
                        .Value = "【" & ws.Name & "】"
                        .Font.Bold = True
                        .Font.Color = vbBlack
                        .Interior.ColorIndex = xlNone
                    End With
                    outRow = outRow + 1
                    
                    ' 5. 遍历数据行生成描述
                    Dim dataRow As Long
                    dataRow = dataStartRow
                    Dim hasContent As Boolean
                    hasContent = False
                    
                    Do
                        Dim seqVal As String
                        seqVal = Trim$(CStr(ws.Cells(dataRow, seqCol).Value))
                        If Len(seqVal) = 0 Then Exit Do
                        
                        Dim desc As String
                        desc = BuildDescriptionForRow(ws, headerRow, dataRow, firstCol, lastCol)
                        
                        If Len(desc) > 0 Then
                            With wsOut.Cells(outRow, 1)
                                .Value = desc
                                .Interior.Color = RGB(255, 192, 0) ' 橙黄色底色
                            End With
                            outRow = outRow + 1
                            hasContent = True
                        End If
                        dataRow = dataRow + 1
                    Loop
                    
                    If hasContent Then
                        processedCount = processedCount + 1
                        ' 6. 插入空行分隔
                        outRow = outRow + 1
                    Else
                        ' 如果虽然有表头但没生成任何描述，回退标题行，清理刚才写入的标题
                        wsOut.Range(wsOut.Cells(startOutRow, 1), wsOut.Cells(outRow, 1)).Clear
                        outRow = startOutRow
                    End If
                End If
            End If
        Next i
    End If
    
    ' 7. 后处理
    If processedCount > 0 Then
        ' 去除最后多余的一个空行
        If outRow > 2 Then outRow = outRow - 1
        
        Call FormatOutputSheet(wsOut, outRow)
        Call ApplyValidationToRowDesc(wsOut)
        MsgBox "已聚合 " & processedCount & " 个工作表的行描述到工作表：" & wsOut.Name, vbInformation
    Else
        ' 如果没有生成任何内容，删除空表
        Application.DisplayAlerts = False
        wsOut.Delete
        Application.DisplayAlerts = True
        MsgBox "在【" & wsMarker.Name & "】之后未找到包含有效“序号”列及数据的工作表。", vbExclamation
    End If
End Sub

Public Sub ImportExternalSheets(Optional control As Object)

    Dim wbTarget As Workbook
    Dim wbSrc As Workbook
    Dim fd As Object
    Dim result As Long
    Dim filePath As String

    On Error GoTo ErrHandler

    Set wbTarget = ActiveWorkbook
    If wbTarget Is Nothing Then
        MsgBox "未找到当前工作簿，请先激活要导入到的工作簿。", vbExclamation
        Exit Sub
    End If

    If wbTarget Is ThisWorkbook Then
        MsgBox "请在要导入的工作簿中点击功能区按钮，而不是在插件文件中。", vbExclamation
        Exit Sub
    End If

    Set fd = Application.FileDialog(3)
    If fd Is Nothing Then Exit Sub

    With fd
        .AllowMultiSelect = False
        .Title = "选择要导入的 Excel 文件"
        .Filters.Clear
        .Filters.Add "Excel 文件", "*.xlsx;*.xls;*.xlsm;*.xlsb"
        result = .Show
        If result <> -1 Then Exit Sub
        If .SelectedItems.Count = 0 Then Exit Sub
        filePath = CStr(.SelectedItems(1))
    End With

    If Len(filePath) = 0 Then Exit Sub

    Set wbSrc = Application.Workbooks.Open(Filename:=filePath, ReadOnly:=True)

    Dim wsSrc As Worksheet
    Dim wsNew As Worksheet
    Dim importedCount As Long
    Dim ur As Range

    importedCount = 0

    For Each wsSrc In wbSrc.Worksheets

        Set ur = Nothing
        On Error Resume Next
        Set ur = wsSrc.UsedRange
        On Error GoTo ErrHandler

        If Not ur Is Nothing Then
            If Application.WorksheetFunction.CountA(ur) > 0 Then
                wsSrc.Copy After:=wbTarget.Worksheets(wbTarget.Worksheets.Count)
                Set wsNew = wbTarget.ActiveSheet
                ProtectOutputSheet wsNew
                importedCount = importedCount + 1
            End If
        End If

    Next wsSrc

    wbSrc.Close SaveChanges:=False

    MsgBox "已从外部文件导入 " & CStr(importedCount) & " 个非空工作表，并设置为只读。", vbInformation

    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wbSrc Is Nothing Then
        wbSrc.Close SaveChanges:=False
    End If
    On Error GoTo 0
    MsgBox "导入外部 Excel 文件时发生错误：" & Err.Description, vbExclamation
End Sub

Private Function SelectTargetSheet() As Worksheet
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox("请选择要处理的工作表中的任意单元格：", "选择数据工作表", Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then
        Set SelectTargetSheet = Nothing
    Else
        Set SelectTargetSheet = rng.Parent
    End If
End Function

Private Function CreateOutputSheet(wb As Workbook, baseName As String) As Worksheet
    Dim name As String
    Dim idx As Long
    Dim ws As Worksheet

    name = baseName
    idx = 1

    Do
        On Error Resume Next
        Set ws = wb.Worksheets(name)
        On Error GoTo 0

        If ws Is Nothing Then
            Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
            ws.name = name
            Set CreateOutputSheet = ws
            Exit Function
        Else
            idx = idx + 1
            name = baseName & "(" & CStr(idx) & ")"
            Set ws = Nothing
        End If
    Loop
End Function

Private Function IsRowEmpty(ws As Worksheet, rowIndex As Long, firstCol As Long, lastCol As Long) As Boolean
    Dim c As Long
    For c = firstCol To lastCol
        If Len(Trim$(CStr(ws.Cells(rowIndex, c).Value))) <> 0 Then
            IsRowEmpty = False
            Exit Function
        End If
    Next c
    IsRowEmpty = True
End Function

Private Function DetectDataRegion(ws As Worksheet, _
                                 ByRef headerRow As Long, _
                                 ByRef dataStartRow As Long, _
                                 ByRef firstCol As Long, _
                                 ByRef lastCol As Long, _
                                 ByRef seqCol As Long) As Boolean
    Dim maxSearchRow As Long
    Dim r As Long
    Dim c As Long
    Dim headerFound As Boolean
    Dim textValue As String

    maxSearchRow = 20
    firstCol = 1
    seqCol = 0

    headerFound = False
    For r = 1 To maxSearchRow
        For c = 1 To ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
            textValue = Trim$(CStr(ws.Cells(r, c).Value))
            If Len(textValue) > 0 Then
                If StrComp(textValue, "序号", vbTextCompare) = 0 Then
                    headerRow = r
                    seqCol = c
                    headerFound = True
                    Exit For
                End If
            End If
        Next c
        If headerFound Then Exit For
    Next r

    If Not headerFound Then
        headerRow = 3
        dataStartRow = 4
        firstCol = 1
        lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
        DetectDataRegion = False
        Exit Function
    End If

    dataStartRow = headerRow + 1
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    DetectDataRegion = True
End Function

Private Function BuildDescriptionForRow(ws As Worksheet, headerRow As Long, dataRow As Long, firstCol As Long, lastCol As Long) As String
    Dim result As String
    Dim c As Long
    Dim headerText As String
    Dim cellText As String
    Dim cleanText As String
    Dim cleanHeader As String
    Dim firstField As Boolean

    result = ws.name & "："
    firstField = True

    For c = firstCol To lastCol
        headerText = CStr(ws.Cells(headerRow, c).Value)
        cleanHeader = Trim$(headerText)

        If Len(cleanHeader) > 0 Then
            cleanHeader = Replace(cleanHeader, vbCrLf, " ")
            cleanHeader = Replace(cleanHeader, vbCr, " ")
            cleanHeader = Replace(cleanHeader, vbLf, " ")
            cleanHeader = Trim$(cleanHeader)

            If StrComp(cleanHeader, "序号", vbTextCompare) <> 0 Then
                cellText = CStr(ws.Cells(dataRow, c).Value)
                cleanText = Trim$(cellText)

                If Len(cleanText) > 0 Then
                    cleanText = Replace(cleanText, vbCrLf, " ")
                    cleanText = Replace(cleanText, vbCr, " ")
                    cleanText = Replace(cleanText, vbLf, " ")
                    cleanText = Trim$(cleanText)

                    If firstField Then
                        result = result & cleanHeader & "：" & cleanText
                        firstField = False
                    Else
                        result = result & "，" & cleanHeader & "：" & cleanText
                    End If
                End If
            End If
        End If
    Next c

    If firstField Then
        BuildDescriptionForRow = ""
    Else
        BuildDescriptionForRow = result
    End If
End Function

Private Sub FormatOutputSheet(ws As Worksheet, lastRow As Long)
    If lastRow < 2 Then Exit Sub

    With ws.Columns(1)
        .AutoFit
        .WrapText = True
    End With

    With ws.Rows(1)
        .Font.Bold = True
    End With

    ws.Rows("1:" & lastRow).AutoFit

    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub ProtectOutputSheet(ws As Worksheet)
    On Error Resume Next
    
    If ws.ProtectContents Then
        ws.Unprotect
    End If
    
    ws.Cells.Locked = True
    
    ' 允许格式化、排序等，减少复制粘贴时的干扰
    ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, _
               AllowFormattingCells:=True, AllowFormattingColumns:=True, _
               AllowFormattingRows:=True, AllowSorting:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
    
    On Error GoTo 0
End Sub

Private Sub ApplyValidationToRowDesc(ws As Worksheet)
    On Error Resume Next
    If ws.ProtectContents Then ws.Unprotect
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    
    Dim rng As Range
    Set rng = ws.Range("A2:A" & lastRow)
    
    ' 解锁单元格，允许删除/复制
    rng.Locked = False
    
    ' 应用数据验证，禁止修改
    With rng.Validation
        .Delete
        .Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, Operator:= _
        xlBetween, Formula1:="=FALSE"
        .IgnoreBlank = True
        .InCellDropdown = False
        .InputTitle = ""
        .ErrorTitle = "受限单元格"
        .ErrorMessage = "此单元格内容由系统生成，禁止直接修改。" & vbCrLf & "如需清除内容，请按 Delete 键。"
        .ShowInput = False
        .ShowError = True
    End With
    
    ' 不保护工作表，以便用户自由使用其他列
    On Error GoTo 0
End Sub
