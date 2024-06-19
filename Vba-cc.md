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