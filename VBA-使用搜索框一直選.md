<source lang="vb">
Option Explicit
Function IsExist(value1 As Variant) As Integer
    Dim i As Integer
    
   For i = 0 To LB2.ListCount - 1
        If LB2.List(i) = value1 Then
            IsExist = True
            Exit Function
        End If
    Next i
    
    IsExist = False ' 返回 -1 表示未找到
End Function
Private Sub Btn3_Click()
    Dim selectedItem As String
    Dim i As Integer
    ' 獲取 ListBox1 中被選中的項
       For i = 0 To LB1.ListCount - 1
        If LB1.Selected(i) Then
            Dim isT As Boolean
            If IsExist(LB1.List(i)) = False Then
                LB2.AddItem LB1.List(i)
                LB2.Selected(LB2.ListCount - 1) = True
            End If
        End If
    Next i

End Sub

Private Sub CommandButton1_Click()
    Dim ws As Worksheet
    Dim listBox As Object  ' ListBox 控制項物件
    Dim dataRange As Range
    Dim cell As Range
    Dim rowData As String
    
    ' 獲取當前活動的工作表
    Set ws = ThisWorkbook.Sheets("Device")  ' 修改為你的工作表名稱
    
    ' 清空現有資料
    LB1.Clear
    
    ' 定義資料範圍，假設資料從 A2 開始
    Set dataRange = ws.Range("A2:A" & ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
    
    ' 遍歷資料範圍，將每行資料添加到 ListBox 中
    For Each cell In dataRange
        rowData = cell.value
        ' 添加數據到 ListBox
        LB1.AddItem rowData
    Next cell
    
    ' 根據需要調整 ListBox 的寬度和高度
    ' 例如：listBox.Width = 300  ' 設置寬度
    '      listBox.Height = 200 ' 設置高度
    
End Sub


Private Sub CommandButton2_Click()
    Dim ws As Worksheet
    Dim listBox As Object
    ' ListBox 控制項物件
    Dim dataRange As Range
    Dim cell As Range
    Dim rowData As String
    Dim searchText As String
    '獲取當前活動的工作表
    Set ws = ThisWorkbook.Sheets("Device")
    ' 修改為你的工作表名稱
    ' 清空現有資料
    LB1.Clear
    ' 要搜索的文本
    searchText = TB1.value
    ' 定義資料範圍，假設資料從 A2 開始
    Set dataRange = ws.Range("A2:A" & ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
    ' 遍歷資料範圍，將符合搜索文本開頭的每行資料添加到 ListBox 中
    For Each cell In dataRange
    rowData = cell.value
    ' 檢查是否以搜索文本開頭
    If Left(rowData, Len(searchText)) = searchText Then
    ' 添加數據到ListBox
     LB1.AddItem rowData
    End If
    Next cell
    
End Sub



</source>
