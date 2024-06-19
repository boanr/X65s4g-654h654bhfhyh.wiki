要在 VBA 中创建一个包含两个 ListBox 和一个按钮的 UserForm，并实现点击第一个 ListBox 里的某个选项（例如 "a"），然后点击按钮来连接 SQL 数据库并将查询结果填充到第二个 ListBox 中，你可以按照以下步骤进行：

创建 UserForm 和控件：

在 VBA 编辑器中，插入一个新的 UserForm。
在 UserForm 上添加两个 ListBox（命名为 ListBox1 和 ListBox2）。
添加一个 CommandButton（命名为 CommandButton1）。
编写 VBA 代码：

在 UserForm 的代码窗口中编写代码以连接数据库并执行查询。
以下是示例代码：

vba
複製程式碼
Option Explicit

' 在 UserForm 初始化时，填充 ListBox1
Private Sub UserForm_Initialize()
    ' 假设要填充 ListBox1 的选项
    With ListBox1
        .AddItem "a"
        .AddItem "b"
        .AddItem "c"
    End With
End Sub

' 当点击按钮时，执行 SQL 查询并填充 ListBox2
Private Sub CommandButton1_Click()
    Dim cn As Object
    Dim rs As Object
    Dim sql As String
    Dim selectedItem As String

    ' 获取 ListBox1 中选中的项
    selectedItem = ListBox1.Value
    If selectedItem = "" Then
        MsgBox "请先选择一个选项"
        Exit Sub
    End If

    ' 创建 ADODB.Connection 对象
    Set cn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")

    ' 连接到数据库 (请根据实际情况修改连接字符串)
    cn.Open "Provider=SQLOLEDB;Data Source=服务器地址;Initial Catalog=数据库名;User ID=用户名;Password=密码;"

    ' SQL 查询语句
    sql = "SELECT cc FROM table WHERE aa = '" & selectedItem & "'"

    ' 执行查询
    rs.Open sql, cn

    ' 清空 ListBox2
    ListBox2.Clear

    ' 将查询结果填充到 ListBox2
    Do While Not rs.EOF
        ListBox2.AddItem rs.Fields("cc").Value
        rs.MoveNext
    Loop

    ' 关闭连接
    rs.Close
    cn.Close
    Set rs = Nothing
    Set cn = Nothing
End Sub
详细步骤说明：
创建 UserForm 和控件：

打开 VBA 编辑器（ALT + F11）。
插入一个新的 UserForm（Insert -> UserForm）。
在工具箱中拖动两个 ListBox 和一个 CommandButton 到 UserForm 上。
选择第一个 ListBox，设置 Name 属性为 ListBox1。
选择第二个 ListBox，设置 Name 属性为 ListBox2。
选择 CommandButton，设置 Name 属性为 CommandButton1，并将 Caption 属性设置为你想要显示的文本（例如“查询”）。
编写初始化代码：

在 UserForm 的代码窗口中，编写 UserForm_Initialize 子程序来填充 ListBox1。
编写按钮点击事件代码：

在 UserForm 的代码窗口中，编写 CommandButton1_Click 子程序来连接数据库、执行 SQL 查询并填充 ListBox2。
注意事项：
请根据实际情况修改连接字符串 (cn.Open "Provider=SQLOLEDB;Data Source=服务器地址;Initial Catalog=数据库名;User ID=用户名;Password=密码;")。
确保数据库中存在与查询相符的数据。
如果使用的是其他类型的数据库（例如 Access），需要更改连接字符串和 Provider。
这样，当你在 ListBox1 中选择 "a" 并点击按钮时，程序会连接到数据库并将查询结果填充到 ListBox2 中。
–----------------------------------------
你可以扩展 UserForm 的功能，在 ListBox2 中选择多个项目，并在点击第二个按钮后，将查询结果显示在 Excel 工作表上。下面是详细的步骤和示例代码：

在 UserForm 上添加第二个按钮：

打开 UserForm 设计器，添加一个新的 CommandButton（命名为 CommandButton2），设置其 Caption 属性为 "查询并显示"。
编写第二个按钮的点击事件代码：

在 UserForm 的代码窗口中，编写 CommandButton2_Click 子程序来处理多项选择并执行 SQL 查询，然后将结果显示在 Excel 工作表上。
以下是完整的代码示例：

vba
複製程式碼
Option Explicit

' 在 UserForm 初始化时，填充 ListBox1
Private Sub UserForm_Initialize()
    ' 假设要填充 ListBox1 的选项
    With ListBox1
        .AddItem "a"
        .AddItem "b"
        .AddItem "c"
    End With
End Sub

' 当点击第一个按钮时，执行 SQL 查询并填充 ListBox2
Private Sub CommandButton1_Click()
    Dim cn As Object
    Dim rs As Object
    Dim sql As String
    Dim selectedItem As String

    ' 获取 ListBox1 中选中的项
    selectedItem = ListBox1.Value
    If selectedItem = "" Then
        MsgBox "请先选择一个选项"
        Exit Sub
    End If

    ' 创建 ADODB.Connection 对象
    Set cn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")

    ' 连接到数据库 (请根据实际情况修改连接字符串)
    cn.Open "Provider=SQLOLEDB;Data Source=服务器地址;Initial Catalog=数据库名;User ID=用户名;Password=密码;"

    ' SQL 查询语句
    sql = "SELECT cc FROM table WHERE aa = '" & selectedItem & "'"

    ' 执行查询
    rs.Open sql, cn

    ' 清空 ListBox2
    ListBox2.Clear

    ' 将查询结果填充到 ListBox2
    Do While Not rs.EOF
        ListBox2.AddItem rs.Fields("cc").Value
        rs.MoveNext
    Loop

    ' 关闭连接
    rs.Close
    cn.Close
    Set rs = Nothing
    Set cn = Nothing
End Sub

' 当点击第二个按钮时，获取 ListBox2 中选中的项并执行 SQL 查询，然后将结果显示在 Excel 工作表上
Private Sub CommandButton2_Click()
    Dim cn As Object
    Dim rs As Object
    Dim sql As String
    Dim i As Integer
    Dim selectedValues As String
    Dim ws As Worksheet
    Dim rowNum As Integer

    ' 获取 ListBox2 中选中的项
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
        MsgBox "请先选择一个或多个项"
        Exit Sub
    End If

    ' 创建 ADODB.Connection 对象
    Set cn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")

    ' 连接到数据库 (请根据实际情况修改连接字符串)
    cn.Open "Provider=SQLOLEDB;Data Source=服务器地址;Initial Catalog=数据库名;User ID=用户名;Password=密码;"

    ' SQL 查询语句
    sql = "SELECT * FROM table WHERE " & selectedValues

    ' 执行查询
    rs.Open sql, cn

    ' 在新的工作表中显示查询结果
    Set ws = ThisWorkbook.Worksheets.Add
    rowNum = 1

    ' 将字段名称添加到工作表的第一行
    For i = 0 To rs.Fields.Count - 1
        ws.Cells(rowNum, i + 1).Value = rs.Fields(i).Name
    Next i

    rowNum = rowNum + 1

    ' 将记录添加到工作表
    Do While Not rs.EOF
        For i = 0 To rs.Fields.Count - 1
            ws.Cells(rowNum, i + 1).Value = rs.Fields(i).Value
        Next i
        rs.MoveNext
        rowNum = rowNum + 1
    Loop

    ' 关闭连接
    rs.Close
    cn.Close
    Set rs = Nothing
    Set cn = Nothing

    MsgBox "查询结果已显示在新的工作表中"
End Sub
详细步骤说明：
创建 UserForm 和控件：

打开 VBA 编辑器（ALT + F11）。
插入一个新的 UserForm（Insert -> UserForm）。
在工具箱中拖动两个 ListBox 和两个 CommandButton 到 UserForm 上。
选择第一个 ListBox，设置 Name 属性为 ListBox1。
选择第二个 ListBox，设置 Name 属性为 ListBox2。
选择第一个 CommandButton，设置 Name 属性为 CommandButton1，并将 Caption 属性设置为 "查询"。
选择第二个 CommandButton，设置 Name 属性为 CommandButton2，并将 Caption 属性设置为 "查询并显示"。
编写初始化代码：

在 UserForm 的代码窗口中，编写 UserForm_Initialize 子程序来填充 ListBox1。
编写第一个按钮的点击事件代码：

在 UserForm 的代码窗口中，编写 CommandButton1_Click 子程序来连接数据库、执行 SQL 查询并填充 ListBox2。
编写第二个按钮的点击事件代码：

在 UserForm 的代码窗口中，编写 CommandButton2_Click 子程序来获取 ListBox2 中选中的项、执行 SQL 查询并将结果显示在新的 Excel 工作表上。
注意事项：
请根据实际情况修改连接字符串 (cn.Open "Provider=SQLOLEDB;Data Source=服务器地址;Initial Catalog=数据库名;User ID=用户名;Password=密码;")。
确保数据库中存在与查询相符的数据。
如果使用的是其他类型的数据库（例如 Access），需要更改连接字符串和 Provider。
在运行代码之前，确保已经引用了 Microsoft ActiveX Data Objects Library（在 VBA 编辑器中，点击 Tools -> References，然后选择合适的 ADODB 库版本）。