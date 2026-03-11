Imports System.Data.SQLite

Module ACTIVITY_REPORTS

    Public Sub AddActivityLog(username As String, activity As String, tableName As String, recordId As Integer)
        Using con As New SQLiteConnection(TAZZAS.connString)
            con.Open()

            Dim sql As String = "INSERT INTO activity_logs(username, action, table_name, record_id, timestamp)
                             VALUES(@u, @a, @t, @id, datetime('now','localtime'))"

            Using cmd As New SQLiteCommand(sql, con)
                cmd.Parameters.AddWithValue("@u", username)
                cmd.Parameters.AddWithValue("@a", activity)
                cmd.Parameters.AddWithValue("@t", tableName)
                cmd.Parameters.AddWithValue("@id", recordId)
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub


    Public Sub LogAdd(adminId As String, tableName As String, action As String)
        ' adminId comes from Label1.Text
        AddActivityLog(adminId, action, tableName, 0) ' 0 if you don’t have the actual record ID
    End Sub

    ' LOG UPDATE
    Public Sub Logupdate(adminId As String, tableName As String, action As String)
        ' adminId comes from Label1.Text
        AddActivityLog(adminId, action, tableName, 0) ' 0 if you don’t have the actual record ID
    End Sub

    ' LOG DELETE
    Public Sub Logdelete(adminId As String, tableName As String, action As String)
        ' adminId comes from Label1.Text
        AddActivityLog(adminId, action, tableName, 0) ' 0 if you don’t have the actual record ID
    End Sub

End Module
