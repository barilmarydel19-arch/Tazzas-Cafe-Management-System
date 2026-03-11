
Imports System.Data.SqlClient
Imports System.Data.SQLite
Public Class TimeinandOut
    Private Sub LoadAttendance()
        Try
            ' --- 1️⃣ Load attendance data into DataTable ---
            Dim dt As New DataTable()
            Dim employeeName As String = Label5.Text.Trim() ' get the label text

            ' Use a parameterized query (safe)
            Dim sqlSelect As String = "SELECT * FROM attendance_simple WHERE name = @name;"

            Using con As New SQLiteConnection(connString)
                con.Open()

                Using cmd As New SQLiteCommand(sqlSelect, con)
                    cmd.Parameters.AddWithValue("@name", employeeName) ' pass Label5 text
                    Using adapter As New SQLiteDataAdapter(cmd)
                        adapter.Fill(dt)
                    End Using
                End Using
            End Using

            ' --- 2️⃣ Bind to DataGridView ---
            DataGridView1.DataSource = dt

            ' --- 3️⃣ Optional formatting ---
            With DataGridView1
                .RowTemplate.Height = 40
                .RowHeadersVisible = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .AllowUserToAddRows = False
                .ReadOnly = True
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = True
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading attendance_simple: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub DesignDataGridView()
        With DataGridView1
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            .ColumnHeadersHeight = 35
            .RowTemplate.Height = 30
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .ReadOnly = True
            .AllowUserToAddRows = False
            .AllowUserToDeleteRows = False
            .AllowUserToResizeRows = False
            .AllowUserToResizeColumns = False
            .BackgroundColor = Color.White
            .GridColor = Color.LightGray

            ' Header design
            .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
            .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
            .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 11, FontStyle.Bold)
            .EnableHeadersVisualStyles = False

            ' Row design
            .DefaultCellStyle.Font = New Font("Segoe UI", 10)
            .DefaultCellStyle.ForeColor = Color.Black
            .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
            .DefaultCellStyle.SelectionForeColor = Color.Black
        End With
    End Sub
    Private Sub InitializeAttendanceDB()
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()



                ' ATTENDANCE TABLE
                Using cmd As New SQLiteCommand(
                    "CREATE TABLE IF NOT EXISTS attendance_simple (
                        attendance_id INTEGER PRIMARY KEY AUTOINCREMENT,
                        date TEXT NOT NULL,
                        name TEXT NOT NULL,
                        time TEXT NOT NULL,
                        timestamp TEXT NOT NULL,
                        status TEXT,
                        image BLOB
                    );", con)
                    cmd.ExecuteNonQuery()
                End Using



            End Using

        Catch ex As Exception
            MessageBox.Show("DB Init Error: " & ex.Message,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub Guna2TextBox20_KeyDown(sender As Object, e As KeyEventArgs) _
        Handles Guna2TextBox20.KeyDown

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True

            Dim scannedQR As String = Guna2TextBox20.Text.Trim()
            Guna2TextBox20.Clear()

            If scannedQR = "" Then Exit Sub
            MessageBox.Show("Attendance already recorded today.",
               "Locked",
               MessageBoxButtons.OK,
               MessageBoxIcon.Information)

        End If
    End Sub
    Private Sub RecordAttendanceFromQRString(scannedQR As String)

        Debug.WriteLine("ATTENDANCE CALL @ " & DateTime.Now.ToString("HH:mm:ss.fff") &
                    " | QR=[" & scannedQR & "]")

        Try
            scannedQR = scannedQR.Trim()
            If String.IsNullOrWhiteSpace(scannedQR) Then Exit Sub

            Using con As New SQLiteConnection(connString)
                con.Open()

                '-------------------------------------------
                ' FIND USER
                '-------------------------------------------
                Dim username As String = Nothing

                Using cmd As New SQLiteCommand("SELECT USERNAME FROM USERS WHERE QRtext=@qr LIMIT 1;", con)
                    cmd.Parameters.AddWithValue("@qr", scannedQR)

                    Using r = cmd.ExecuteReader()
                        If r.Read() Then
                            username = r("USERNAME").ToString()
                        Else
                            MessageBox.Show("QR not registered!", "Not Found", MessageBoxButtons.OK, MessageBoxIcon.Error)
                            Exit Sub
                        End If
                    End Using
                End Using

                '-------------------------------------------
                ' DATE / TIME
                '-------------------------------------------
                Dim nowTime As DateTime = DateTime.Now
                Dim today As String = nowTime.ToString("yyyy-MM-dd")
                Dim timeText As String = nowTime.ToString("h:mm tt") ' 8:00 AM format

                '-------------------------------------------
                ' CHECK TODAY ATTENDANCE
                '-------------------------------------------
                Dim todayCount As Integer
                Using cmd As New SQLiteCommand("SELECT COUNT(*) FROM attendance_simple WHERE name=@name AND date=@date;", con)
                    cmd.Parameters.AddWithValue("@name", username)
                    cmd.Parameters.AddWithValue("@date", today)
                    todayCount = Convert.ToInt32(cmd.ExecuteScalar())
                End Using

                '-------------------------------------------
                ' DETERMINE TIME IN / TIME OUT
                '-------------------------------------------
                Dim attendanceType As String = ""
                Dim status As String = ""

                Dim officialIn As New TimeSpan(8, 0, 0)        ' 8:00 AM
                Dim earliestOut As New TimeSpan(8, 1, 0)       ' 8:01 AM
                Dim latestOut As New TimeSpan(20, 0, 0)        ' 8:00 PM
                Dim timeOnly As TimeSpan = nowTime.TimeOfDay

                If todayCount = 0 Then
                    ' First scan = TIME IN
                    attendanceType = "TIME IN"
                    status = If(timeOnly <= officialIn, "Not Late", "Late")

                ElseIf todayCount = 1 Then
                    ' Second scan = TIME OUT
                    If timeOnly < earliestOut OrElse timeOnly > latestOut Then
                        MessageBox.Show("TIME OUT allowed only from 8:01 AM to 8:00 PM.", "Invalid Time", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Exit Sub
                    End If

                    attendanceType = "TIME OUT"
                    status = "Complete"

                Else

                    MessageBox.Show("Attendance already completed today.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Exit Sub
                End If

                '-------------------------------------------
                ' INSERT ATTENDANCE
                '-------------------------------------------
                Using cmd As New SQLiteCommand(
                "INSERT INTO attendance_simple (date, name, time, timestamp, status) VALUES (@date, @name, @time, @ts, @status);", con)
                    cmd.Parameters.AddWithValue("@date", today)
                    cmd.Parameters.AddWithValue("@name", username)
                    cmd.Parameters.AddWithValue("@time", timeText)
                    cmd.Parameters.AddWithValue("@ts", attendanceType)
                    cmd.Parameters.AddWithValue("@status", status)
                    cmd.ExecuteNonQuery()
                End Using

                '-------------------------------------------
                ' CLEAR AND SHOW MESSAGE

                MessageBox.Show(
                $"Attendance Recorded{vbCrLf}Name: {username}{vbCrLf}Type: {attendanceType}{vbCrLf}Status: {status}{vbCrLf}Time: {timeText}",
                "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            End Using

        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub




    Private Sub TimeinandOut_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.KeyPreview = True
        ' 1. Initialize DB and tables FIRST
        InitializeAttendanceDB()
        Guna2TextBox20.Focus()
        LoadAttendance()

    End Sub



    Private Sub Guna2TextBox10_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox10.TextChanged
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' 🔹 Get keyword from Guna2TextBox10
                Dim keyword As String = "%" & Guna2TextBox10.Text & "%"

                ' 🔹 Corrected SQL for attendance_simple
                Dim sql As String =
                "SELECT attendance_id, date, name, time, timestamp " &
                "FROM attendance_simple " &
                "WHERE attendance_id LIKE @key " &
                "OR date LIKE @key " &
                "OR name LIKE @key " &
                "OR time LIKE @key " &
                "OR timestamp LIKE @key " &
                "ORDER BY attendance_id DESC;"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@key", keyword)

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable
                        da.Fill(dt)
                        DataGridView1.DataSource = dt
                    End Using
                End Using
            End Using

            ' ---------------- Optional: reapply DataGridView styling here ----------------

        Catch ex As Exception
            MessageBox.Show("Search Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub Guna2Button7_Click(sender As Object, e As EventArgs) Handles Guna2Button7.Click

    End Sub

    Private Sub TimeinandOut_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        Guna2TextBox20.Focus()
    End Sub

    Private scannedData As String = ""
    Private lastKeystroke As DateTime
    Private Sub TimeinandOut_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
        ' Time between keystrokes
        Dim elapsed As TimeSpan = DateTime.Now - lastKeystroke
        lastKeystroke = DateTime.Now

        ' If too slow, assume manual typing
        If elapsed.TotalMilliseconds > 50 Then
            scannedData = ""
        End If

        ' Add character to scannedData
        scannedData &= e.KeyChar

        ' If Enter key, treat as end of scan
        If e.KeyChar = ChrW(Keys.Enter) Then
            e.Handled = True

            Dim trimmedQR As String = scannedData.Trim()
            scannedData = ""

            If trimmedQR <> "" Then
                RecordAttendanceFromQRString(trimmedQR)
            End If

            ' Optional delay before clearing
            Guna2TextBox20.Clear()
        End If

        ' Ensure Guna2TextBox20 is focused if no other textbox is focused
        EnsureScannerTextboxFocused()
    End Sub


    Private Sub EnsureScannerTextboxFocused()
        ' If Guna2TextBox20 is already focused, do nothing
        If Guna2TextBox20.Focused Then Return

        ' Check if any other textbox is focused (including Guna2TextBox1-19)
        Dim anyTextboxFocused As Boolean = False
        CheckFocus(Me.Controls, anyTextboxFocused)

        ' If no other textbox is focused, focus Guna2TextBox20
        If Not anyTextboxFocused Then
            Guna2TextBox20.Focus()
        End If
    End Sub

    ' Recursive check to detect focus in all controls (works with panels, groupboxes, etc.)
    Private Sub CheckFocus(ctrls As System.Windows.Forms.Control.ControlCollection, ByRef focused As Boolean)
        For Each ctrl As System.Windows.Forms.Control In ctrls
            If TypeOf ctrl Is System.Windows.Forms.TextBoxBase AndAlso ctrl.Focused Then
                focused = True
                Exit Sub
            End If
            If ctrl.HasChildren Then
                CheckFocus(ctrl.Controls, focused)
                If focused Then Exit Sub
            End If
        Next
    End Sub

    Private Sub Guna2Button39_Click(sender As Object, e As EventArgs) Handles Guna2Button39.Click
        Dim result = MessageBox.Show("Do you really want to logout?", "Confirm Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            LOGIN.Show()
            Close() ' Correct way to close the app
            LOGIN.Guna2TextBox2.Text = ""
            LOGIN.Guna2TextBox1.Text = ""
        Else
            ' Do nothing (user cancelled)
        End If
    End Sub

    Private Sub Guna2ContainerControl1_Click(sender As Object, e As EventArgs) Handles Guna2ContainerControl1.Click

    End Sub
End Class