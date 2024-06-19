要在 VBA 中創建一個包含兩個 ListBox 和一個按鈕的 UserForm，並實現點擊第一個 ListBox 裡的某個選項（例如 "a"），然後點擊按鈕來連接 SQL 資料庫並將查詢結果填充到第二個 ListBox 中，你可以按照以下步驟進行：
創建 UserForm 和控制項：
在 VBA 編輯器中，插入一個新的 UserForm。 在 UserForm 上添加兩個 ListBox（命名為 ListBox1 和 ListBox2）。 添加一個 CommandButton（命名為 CommandButton1）。 編寫 VBA 代碼：
在 UserForm 的代碼視窗中編寫代碼以連接資料庫並執行查詢。 以下是示例代碼：
vba 複製程式碼 Option Explicit
' 在 UserForm 初始化時，填充 ListBox1 Private Sub UserForm_Initialize() ' 假設要填充 ListBox1 的選項 With ListBox1 .AddItem "a" .AddItem "b" .AddItem "c" End With End Sub
' 當點擊按鈕時，執行 SQL 查詢並填充 
<source lang="vb">
ListBox2 Private Sub CommandButton1_Click() Dim cn As Object Dim rs As Object Dim sql As String Dim selectedItem As String
' 獲取 ListBox1 中選中的項
selectedItem = ListBox1.Value
If selectedItem = "" Then
    MsgBox "請先選擇一個選項"
    Exit Sub
End If

' 創建 ADODB.Connection 對象
Set cn = CreateObject("ADODB.Connection")
Set rs = CreateObject("ADODB.Recordset")

' 連接到資料庫 (請根據實際情況修改連接字串)
cn.Open "Provider=SQLOLEDB;Data Source=伺服器地址;Initial Catalog=資料庫名;User ID=用戶名;Password=密碼;"

' SQL 查詢語句
sql = "SELECT cc FROM table WHERE aa = '" & selectedItem & "'"

' 執行查詢
rs.Open sql, cn

' 清空 ListBox2
ListBox2.Clear

' 將查詢結果填充到 ListBox2
Do While Not rs.EOF
    ListBox2.AddItem rs.Fields("cc").Value
    rs.MoveNext
Loop

' 關閉連接
rs.Close
cn.Close
Set rs = Nothing
Set cn = Nothing
End Sub 詳細步驟說明
</source>
： 創建 UserForm 和控制項：
打開 VBA 編輯器（ALT + F11）。 插入一個新的 UserForm（Insert -> UserForm）。 在工具箱中拖動兩個 ListBox 和一個 CommandButton 到 UserForm 上。 選擇第一個 ListBox，設置 Name 屬性為 ListBox1。 選擇第二個 ListBox，設置 Name 屬性為 ListBox2。 選擇 CommandButton，設置 Name 屬性為 CommandButton1，並將 Caption 屬性設置為你想要顯示的文本（例如“查詢”）。 編寫初始化代碼：
在 UserForm 的代碼視窗中，編寫 UserForm_Initialize 副程式來填充 ListBox1。 編寫按鈕點擊事件代碼：
在 UserForm 的代碼視窗中，編寫 CommandButton1_Click 副程式來連接資料庫、執行 SQL 查詢並填充 ListBox2。 注意事項： 請根據實際情況修改連接字串 (cn.Open "Provider=SQLOLEDB;Data Source=伺服器地址;Initial Catalog=資料庫名;User ID=用戶名;Password=密碼;")。 確保資料庫中存在與查詢相符的資料。 如果使用的是其他類型的資料庫（例如 Access），需要更改連接字串和 Provider。 這樣，當你在 ListBox1 中選擇 "a" 並點擊按鈕時，程式會連接到資料庫並將查詢結果填充到 ListBox2 中。 –---------------------------------------- 你可以擴展 UserForm 的功能，在 ListBox2 中選擇多個項目，並在點擊第二個按鈕後，將查詢結果顯示在 Excel 工作表上。下麵是詳細的步驟和示例代碼：
在 UserForm 上添加第二個按鈕：
打開 UserForm 設計器，添加一個新的 CommandButton（命名為 CommandButton2），設置其 Caption 屬性為 "查詢並顯示"。 編寫第二個按鈕的點擊事件代碼：
在 UserForm 的代碼視窗中，編寫 CommandButton2_Click 副程式來處理多項選擇並執行 SQL 查詢，然後將結果顯示在 Excel 工作表上。 以下是完整的代碼示例：
vba 複製程式碼 Option Explicit
' 在 UserForm 初始化時，填充 ListBox1 Private Sub UserForm_Initialize() ' 假設要填充 ListBox1 的選項 With ListBox1 .AddItem "a" .AddItem "b" .AddItem "c" End With End Sub
' 當點擊第一個按鈕時，執行 SQL 查詢並填充 ListBox2 Private Sub CommandButton1_Click() Dim cn As Object Dim rs As Object Dim sql As String Dim selectedItem As String
' 獲取 ListBox1 中選中的項
selectedItem = ListBox1.Value
If selectedItem = "" Then
    MsgBox "請先選擇一個選項"
    Exit Sub
End If

' 創建 ADODB.Connection 對象
Set cn = CreateObject("ADODB.Connection")
Set rs = CreateObject("ADODB.Recordset")

' 連接到資料庫 (請根據實際情況修改連接字串)
cn.Open "Provider=SQLOLEDB;Data Source=伺服器地址;Initial Catalog=資料庫名;User ID=用戶名;Password=密碼;"

' SQL 查詢語句
sql = "SELECT cc FROM table WHERE aa = '" & selectedItem & "'"

' 執行查詢
rs.Open sql, cn

' 清空 ListBox2
ListBox2.Clear

' 將查詢結果填充到 ListBox2
Do While Not rs.EOF
    ListBox2.AddItem rs.Fields("cc").Value
    rs.MoveNext
Loop

' 關閉連接
rs.Close
cn.Close
Set rs = Nothing
Set cn = Nothing
End Sub
' 當點擊第二個按鈕時，獲取 ListBox2 中選中的項並執行 SQL 查詢，然後將結果顯示在 Excel 工作表上 
<source lang="vb">
Private Sub CommandButton2_Click() Dim cn As Object Dim rs As Object Dim sql As String Dim i As Integer Dim selectedValues As String Dim ws As Worksheet Dim rowNum As Integer
' 獲取 ListBox2 中選中的項
For i = 0 To ListBox2.ListCount - 1
    If ListBox2.Selected(i) Then
        If selectedValues <> "" Then
            selectedValues = selectedValues & " OR cc = '" & ListBox2.List(i) & "'"
        Else
            selectedValues = "cc = '" & ListBox2.List(i) & "'"
        End If
    End If
Next i

If selectedValues = "" Then
    MsgBox "請先選擇一個或多個項"
    Exit Sub
End If

' 創建 ADODB.Connection 對象
Set cn = CreateObject("ADODB.Connection")
Set rs = CreateObject("ADODB.Recordset")

' 連接到資料庫 (請根據實際情況修改連接字串)
cn.Open "Provider=SQLOLEDB;Data Source=伺服器地址;Initial Catalog=資料庫名;User ID=用戶名;Password=密碼;"

' SQL 查詢語句
sql = "SELECT * FROM table WHERE " & selectedValues

' 執行查詢
rs.Open sql, cn

' 在新的工作表中顯示查詢結果
Set ws = ThisWorkbook.Worksheets.Add
rowNum = 1

' 將欄位名稱添加到工作表的第一行
For i = 0 To rs.Fields.Count - 1
    ws.Cells(rowNum, i + 1).Value = rs.Fields(i).Name
Next i

rowNum = rowNum + 1

' 將記錄添加到工作表
Do While Not rs.EOF
    For i = 0 To rs.Fields.Count - 1
        ws.Cells(rowNum, i + 1).Value = rs.Fields(i).Value
    Next i
    rs.MoveNext
    rowNum = rowNum + 1
Loop

' 關閉連接
rs.Close
cn.Close
Set rs = Nothing
Set cn = Nothing
</source>

MsgBox "查詢結果已顯示在新的工作表中"
End Sub 詳細步驟說明： 創建 UserForm 和控制項：
打開 VBA 編輯器（ALT + F11）。 插入一個新的 UserForm（Insert -> UserForm）。 在工具箱中拖動兩個 ListBox 和兩個 CommandButton 到 UserForm 上。 選擇第一個 ListBox，設置 Name 屬性為 ListBox1。 選擇第二個 ListBox，設置 Name 屬性為 ListBox2。 選擇第一個 CommandButton，設置 Name 屬性為 CommandButton1，並將 Caption 屬性設置為 "查詢"。 選擇第二個 CommandButton，設置 Name 屬性為 CommandButton2，並將 Caption 屬性設置為 "查詢並顯示"。 編寫初始化代碼：
在 UserForm 的代碼視窗中，編寫 UserForm_Initialize 副程式來填充 ListBox1。 編寫第一個按鈕的點擊事件代碼：
在 UserForm 的代碼視窗中，編寫 CommandButton1_Click 副程式來連接資料庫、執行 SQL 查詢並填充 ListBox2。 編寫第二個按鈕的點擊事件代碼：
在 UserForm 的代碼視窗中，編寫 CommandButton2_Click 副程式來獲取 ListBox2 中選中的項、執行 SQL 查詢並將結果顯示在新的 Excel 工作表上。 注意事項： 請根據實際情況修改連接字串 (cn.Open "Provider=SQLOLEDB;Data Source=伺服器地址;Initial Catalog=資料庫名;User ID=用戶名;Password=密碼;")。 確保資料庫中存在與查詢相符的資料。 如果使用的是其他類型的資料庫（例如 Access），需要更改連接字串和 Provider。 在運行代碼之前，確保已經引用了 Microsoft ActiveX Data Objects Library（在 VBA 編輯器中，點擊 Tools -> References，然後選擇合適的 ADODB 庫版本）。

