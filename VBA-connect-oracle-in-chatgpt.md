Sub ImportDataFromOracle()
    Dim conn As Object
    Dim rs As Object
    Dim connectionString As String
    Dim sqlQuery As String
    Dim row As Long
    Dim col As Long
    
    ' Replace with your Oracle connection details
    Dim oracleServer As String
    Dim oraclePort As String
    Dim oracleService As String
    Dim oracleUser As String
    Dim oraclePassword As String
    
    oracleServer = "your_oracle_server"
    oraclePort = "your_oracle_port"
    oracleService = "your_oracle_service_name"
    oracleUser = "your_username"
    oraclePassword = "your_password"
    
    ' Build the connection string
    connectionString = "Provider=OraOLEDB.Oracle;" & _
                       "Data Source=(DESCRIPTION=(ADDRESS_LIST=" & _
                       "(ADDRESS=(PROTOCOL=TCP)(HOST=" & oracleServer & ")(PORT=" & oraclePort & ")))" & _
                       "(CONNECT_DATA=(SERVER=DEDICATED)(SERVICE_NAME=" & oracleService & ")));" & _
                       "User Id=" & oracleUser & ";" & _
                       "Password=" & oraclePassword & ";"
    
    ' Replace with your SQL query
    sqlQuery = "SELECT * FROM your_table"
    
    ' Create a new ADODB connection and recordset
    Set conn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")
    
    On Error GoTo ErrorHandler

    ' Open the connection
    conn.Open connectionString
    
    ' Execute the SQL query
    rs.Open sqlQuery, conn
    
    ' Check if the recordset is not empty
    If Not rs.EOF Then
        ' Get the column names
        For col = 0 To rs.Fields.Count - 1
            Worksheets("Sheet1").Cells(1, col + 1).Value = rs.Fields(col).Name
        Next col
        
        ' Get the data
        row = 2
        Do While Not rs.EOF
            For col = 0 To rs.Fields.Count - 1
                Worksheets("Sheet1").Cells(row, col + 1).Value = rs.Fields(col).Value
            Next col
            rs.MoveNext
            row = row + 1
        Loop
    End If
    
    ' Close the recordset and connection
    rs.Close
    conn.Close

    MsgBox "Data imported successfully!"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
    If Not rs Is Nothing Then
        If rs.State = 1 Then rs.Close
    End If
    If Not conn Is Nothing Then
        If conn.State = 1 Then conn.Close
    End If
End Sub