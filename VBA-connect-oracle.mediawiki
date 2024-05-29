Sub connectOracle()
    '1. 引用ADO工具
    '2. 創建連接對象
    Dim conn As New ADODB.Connection
    '3. 建立數據庫的連接
    strConn = "Driver={Oracle in OraClient11g_home1};Dbq=TNS服務名;Uid=數據庫登錄賬戶;Pwd=數據庫登錄密碼;" 
    conn.Open strConn
    MsgBox ("連接成功！" & vbCrLf & "數據庫狀態：" & conn.State & vbCrLf & "數據庫版本：" & conn.Version)
    conn.Close 
    Set conn = Nothing
End Sub