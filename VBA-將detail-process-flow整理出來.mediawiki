<source lang="vb">
Option Explicit

'此模組要求 抓取 DETAIL REPORT
'FUn 指function、OP 指 OUTPUT
Dim row As Integer
Dim col As Integer
Dim FUnCEN_OP As Integer
Dim finding_val1(99) As Integer '找第一台機檯位置
Dim finding_val2(99) As Integer '找最後一台機檯位置
Dim finding_val3(99) As Integer '找stage_name
Dim DOLOOP_INDEX As Integer
Dim dict As Object
Public Sub main()
    Call InitializeExcelColumnRef
    DOLOOP_INDEX = 0
    FUnCEN_OP = CountEquipmentNo
    FindingRef FUnCEN_OP, finding_val1, finding_val2, finding_val3
    WriteArrayToColumn "O", finding_val1
    WriteArrayToColumn "P", finding_val2
    WriteArrayToColumn "Q", finding_val3
    CopyValueToNewSheet finding_val1, finding_val2, finding_val3, FUnCEN_OP
End Sub

Private Function CountEquipmentNo() As Integer
    Dim ws As Worksheet
    Dim findRange As Range
    Dim firstAddress As String
    Dim count As Integer
    
    ' Set the worksheet (這裡假設工作表是當前活動的工作表)
    Set ws = ActiveSheet
    
    ' Initialize the counter
    count = 0
    
    ' Find the first occurrence of "EquipmentNo"
    Set findRange = ws.Cells.Find(What:="EquipmentNo", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False, SearchOrder:=xlByRows, SearchDirection:=xlNext, After:=ws.Cells(1, 1))
    
    ' Check if "EquipmentNo" is found
    If Not findRange Is Nothing Then
        ' Store the first found address
        firstAddress = findRange.Address
        
        Do
            ' Increase the counter
            count = count + 1
            
            ' Find the next occurrence of "EquipmentNo"
            Set findRange = ws.Cells.FindNext(findRange)
            
        ' Loop until it returns to the first found cell
        Loop While Not findRange Is Nothing And findRange.Address <> firstAddress
    End If
    
    ' Return the count of "EquipmentNo"
    CountEquipmentNo = count
    
End Function



Private Function OPNOSheetFinding(ByRef txt As String) As String
'暫時沒用到
      Sheets("OPNO").Select
      Range("A1").Select
           Cells.Find(What:=txt, After:=ActiveCell, LookIn:=xlFormulas2, LookAt _
        :=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:= _
        False, MatchByte:=False, SearchFormat:=False).Activate
    '在VBE中，相對位址就用到一個字offset, 「歸零」的意思。
    OPNOSheetFinding = ActiveCell.Offset(0, 0).Range("B1").Text
End Function

Private Sub FindingRef(ByVal txt As Integer, ByRef PARA1() As Integer, ByRef PARA2() As Integer, ByRef PARA3() As Integer)
      '找到EquipmentNo跟到底的位置
      Dim thisFunctionCount As Integer
      Dim offsetCell As Range
      Dim i As Integer
      Dim j As Integer
      thisFunctionCount = 1
      Sheets("DETAIL").Select

      
      For i = thisFunctionCount To txt
        Range("A1").Select 'Find在VBA從指定格由下往上找，記得要有這個
        Cells.Find(What:="EquipmentNo", After:=ActiveCell, LookIn:=xlFormulas2, LookAt _
        :=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:= _
        False, MatchByte:=False, SearchFormat:=False).Activate
        For j = 1 To thisFunctionCount - 1
           Cells.FindNext(After:=ActiveCell).Activate
        Next j
        'MsgBox ActiveCell.row

        PARA1(thisFunctionCount) = ActiveCell.row + 1
        PARA3(thisFunctionCount) = ActiveCell.row - 1
        'MsgBox "PARA1為" & thisFunctionCount & " 時位置為" & ActiveCell.row
        If ActiveCell.End(xlDown).row < 999 Then
            PARA2(thisFunctionCount) = ActiveCell.End(xlDown).row
        Else
            PARA2(thisFunctionCount) = ActiveCell.row - 1
        End If
        

        'MsgBox "PARA2為" & thisFunctionCount & " 時位置為" & ActiveCell.End(xlUp).row
        thisFunctionCount = thisFunctionCount + 1

      Next i


        
        

End Sub
Private Sub WriteArrayToColumn(ByVal assignColumn As String, ByRef paraArray() As Integer)
    '寫入工作表
    ' 計算數組的元素個數
    Dim elementCount As Integer
    Dim ws As Worksheet
    Dim i As Integer
    ' Set the worksheet (這裡假設工作表是當前活動的工作表)
    Set ws = ActiveSheet
    elementCount = UBound(paraArray) - LBound(paraArray) + 1
    ' 將數組中的值寫入O欄 (第15列)
    For i = 0 To elementCount - 1#
        ws.Cells(i + 1, dict(assignColumn)).value = paraArray(i)
    Next i
End Sub
Public Static Sub InitializeExcelColumnRef()
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' 添加DICT值
    dict.Add "A", 1
    dict.Add "B", 2
    dict.Add "C", 3
    dict.Add "D", 4
    dict.Add "E", 5
    dict.Add "F", 6
    dict.Add "G", 7
    dict.Add "H", 8
    dict.Add "I", 9
    dict.Add "J", 10
    dict.Add "K", 11
    dict.Add "L", 12
    dict.Add "M", 13
    dict.Add "N", 14
    dict.Add "O", 15
    dict.Add "P", 16
    dict.Add "Q", 17
    dict.Add "R", 18
    dict.Add "S", 19
    dict.Add "T", 20
    dict.Add "U", 21
    dict.Add "V", 22
    dict.Add "W", 23
    dict.Add "X", 24
    dict.Add "Y", 25
    dict.Add "Z", 26

    
End Sub
Sub CopyValueToNewSheet(ByRef PARA1() As Integer, ByRef PARA2() As Integer, ByRef PARA3() As Integer, ByVal txt As Integer)
    Dim ws As Worksheet
    Dim NewWs As Worksheet
    Dim Stage_NameValue As Variant
    Dim Tool_nameValue As Variant
    Dim useCol As Integer '定義NewWs用過的col，每次寫入要重新歸回2
    Dim useRow As Integer '定義NewWs用過的row
    Dim FUnIndex As Integer '定義PARA系列有被記錄到的row，通常從row=2
    Dim i As Integer 'for要用,指定寫進新工作表的位置
    Dim j As Integer 'for要用,para系列有幾筆
    FUnIndex = 1
    useRow = 4
    ' 新增工作表
    Set NewWs = ThisWorkbook.Sheets.Add
    '指定現在工作表
    Set ws = ThisWorkbook.Sheets("DETAIL")
    '複製stage name
    NewWs.Cells(1, 1) = ws.Cells(2, 1).value
    NewWs.Cells(1, 2) = ws.Cells(2, 2).value
    NewWs.Cells(2, 1) = ws.Cells(6, 1).value
    NewWs.Cells(2, 2) = ws.Cells(6, 2).value
    NewWs.Cells(3, 1) = "STAGE_NAME"
    NewWs.Cells(3, 2) = "Available machines"
    MsgBox PARA3(0) & " " & PARA3(1) & " " & PARA3(9)
    For j = FUnIndex To txt
        Stage_NameValue = ws.Cells(PARA3(j), 2).value
        useCol = 2 '這樣同製程機台會在同一排
        NewWs.Cells(useRow, 1) = Stage_NameValue
        For i = PARA1(j) To PARA2(j)
            Tool_nameValue = ws.Cells(i, 9).value
            NewWs.Cells(useRow, useCol) = Tool_nameValue
            useCol = useCol + 1
        Next i
        useRow = useRow + 1
    Next j

        ' 命名工作表
    On Error Resume Next
    NewWs.Name = "TotalReportSheet"
    On Error GoTo 0


    MsgBox "已全部更新成你要的文件。"
End Sub


</source>