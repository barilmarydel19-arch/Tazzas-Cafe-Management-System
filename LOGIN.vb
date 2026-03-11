Imports System.Data.SQLite
Imports System.Security.Cryptography
Imports System.Text
Imports Guna.UI2.WinForms



Public Class LOGIN


    Private Sub InitializeAttendanceDB()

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
                    ' Already scanned twice today
                    CLEARFIELDS()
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
                '-------------------------------------------
                CLEARFIELDS()
                MessageBox.Show(
                $"Attendance Recorded{vbCrLf}Name: {username}{vbCrLf}Type: {attendanceType}{vbCrLf}Status: {status}{vbCrLf}Time: {timeText}",
                "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            End Using

        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub
    Public Sub CLEARFIELDS()
        Guna2TextBox2.Text = ""
        Guna2TextBox1.Text = ""
        Guna2TextBox3.Text = ""
        Guna2TextBox4.Text = ""
        Guna2TextBox5.Text = ""
        Guna2TextBox6.Text = ""
    End Sub
    ' Event triggered when the form is loaded
    Private Sub LOGIN_Load(sender As Object, e As EventArgs) Handles Me.Load


        Me.KeyPreview = True
        ' 1. Initialize DB and tables FIRST
        InitializeAttendanceDB()
        Guna2TextBox20.Focus()

        CreateDatabase()

        Guna2TextBox2.UseSystemPasswordChar = True
        PictureBox3.Visible = True   ' Show eye icon
        PictureBox6.Visible = False  ' Hide crossed eye icon
    End Sub

    Private Sub CreateDatabase()
        Using con As New SQLiteConnection(TAZZAS.connString)
            con.Open()

            ' Create USERS table if it does not exist
            ' Create USERS table if it does not exist
            Dim sql As String =
                "CREATE TABLE IF NOT EXISTS USERS(" &
                "ID INTEGER PRIMARY KEY AUTOINCREMENT, " &
                "USERNAME TEXT NOT NULL UNIQUE, " &
                "PASSWORD TEXT NOT NULL, " &
                "BESTFRIEND TEXT, " &
                "ROLE TEXT NOT NULL, " &
                "DREAM_JOB TEXT, " &
                "FAV_COFFEE TEXT, " &
                "QRimage TEXT, " &          ' <-- added QR text column
                "QR BLOB);"

            Using cmd As New SQLiteCommand(sql, con)
                cmd.ExecuteNonQuery()
            End Using



        End Using
    End Sub
    Private Function HashPassword(password As String) As String
        Using sha256 As SHA256 = SHA256.Create()
            Dim bytes As Byte() = Encoding.UTF8.GetBytes(password)
            Dim hash As Byte() = sha256.ComputeHash(bytes)
            Dim sb As New StringBuilder()
            For Each b As Byte In hash
                sb.Append(b.ToString("x2")) ' lower-case hex
            Next
            Return sb.ToString()
        End Using
    End Function

    ' ================= LOGIN BUTTON =================
    Private Sub LOG_Click(sender As Object, e As EventArgs) Handles LOG.Click
        Dim username As String = Guna2TextBox1.Text.Trim()
        Dim password As String = Guna2TextBox2.Text.Trim()

        If String.IsNullOrEmpty(username) Or String.IsNullOrEmpty(password) Then
            MessageBox.Show("Please enter both username and password.", "Missing Fields",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Hash password
        Dim hashedPassword As String = HashPassword(password)

        Using con As New SQLiteConnection(TAZZAS.connString)
            Try
                con.Open()

                ' OPTIONAL password upgrade
                UpdatePlainTextPasswordToHash(con, username)

                Dim storedHash As String = ""
                Dim role As String = ""
                Dim userId As Integer = 0

                ' ============================================
                ' READ USER FIRST (NO WRITES YET)
                ' ============================================
                Dim getSql As String = "SELECT id, password, role FROM users WHERE username = @username"
                Using getCmd As New SQLiteCommand(getSql, con)
                    getCmd.Parameters.AddWithValue("@username", username)

                    Using rdr = getCmd.ExecuteReader()
                        If Not rdr.Read() Then
                            ShowLoginError()
                            Exit Sub
                        End If

                        userId = Convert.ToInt32(rdr("id"))
                        storedHash = rdr("password").ToString().Trim()
                        role = rdr("role").ToString().Trim()

                    End Using
                End Using

                ' ============================================
                ' NOW SAFE TO WRITE TO DATABASE
                ' ============================================
                If storedHash = hashedPassword Then

                    ' Write to Activity Log (WITH ID NOW)
                    AddActivityLog(username, "User logged in", "users", userId)

                    ' Redirect based on role
                    Select Case role.ToUpper()
                        Case "ADMIN"
                            DASH.Label1.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label55.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label60.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label61.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label62.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label63.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label64.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label65.Text = username
                            DASH.Show()
                            Me.Hide()
                            DASH.Label66.Text = username
                            DASH.Show()
                            Me.Hide()


                        Case "CASHIER"
                            CASHIER.Label5.Text = username
                            CASHIER.Show()
                            Me.Hide()

                        Case "EMPLOYEE"
                            TimeinandOut.Label5.Text = username
                            TimeinandOut.Show()
                            Me.Hide()

                        Case Else
                            MessageBox.Show("Unknown role: " & role)
                    End Select

                Else
                    ShowLoginError()
                End If

            Catch ex As Exception
                MessageBox.Show("Error: " & ex.Message, "Database Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Using
    End Sub




    ' ================= HELPER TO SHOW LOGIN ERROR =================
    Private Sub ShowLoginError()
        MessageBox.Show("Invalid username or password.", "Login Failed", MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub

    ' ================= HELPER TO UPDATE PLAINTEXT PASSWORDS =================
    Private Sub UpdatePlainTextPasswordToHash(con As SQLiteConnection, username As String)
        ' Check if password is already hashed (length = 64 hex for SHA-256)
        Dim checkSql As String = "SELECT password FROM users WHERE username = @username"
        Using cmd As New SQLiteCommand(checkSql, con)
            cmd.Parameters.AddWithValue("@username", username)
            Dim pwObj = cmd.ExecuteScalar()
            If pwObj IsNot Nothing Then
                Dim pwStr As String = pwObj.ToString()
                If pwStr.Length <> 64 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(pwStr, "^[a-fA-F0-9]{64}$") Then
                    ' Not hashed yet → hash and update
                    Dim hashed = HashPassword(pwStr)
                    Dim updateSql As String = "UPDATE users SET password = @hashed WHERE username = @username"
                    Using updateCmd As New SQLiteCommand(updateSql, con)
                        updateCmd.Parameters.AddWithValue("@hashed", hashed)
                        updateCmd.Parameters.AddWithValue("@username", username)
                        updateCmd.ExecuteNonQuery()
                    End Using
                End If
            End If
        End Using
    End Sub



    ' Toggle password visibility
    Private isPasswordVisible As Boolean = False

    Private Sub PictureBox3_Click(sender As Object, e As EventArgs) Handles PictureBox3.Click
        isPasswordVisible = True
        Guna2TextBox2.UseSystemPasswordChar = False
        PictureBox3.Visible = False
        PictureBox6.Visible = True
    End Sub

    Private Sub PictureBox6_Click(sender As Object, e As EventArgs) Handles PictureBox6.Click
        isPasswordVisible = False
        Guna2TextBox2.UseSystemPasswordChar = True
        PictureBox3.Visible = True
        PictureBox6.Visible = False
    End Sub

    ' Hover effects for logout label


    ' Logout click event
    Private Sub Label3_Click(sender As Object, e As EventArgs)
        Dim result = MessageBox.Show("Do you really want to logout?", "Confirm Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
        If result = DialogResult.Yes Then
            Application.Exit()
        End If
    End Sub

    Private Sub Label1_Click(sender As Object, e As EventArgs) Handles Label1.Click

        PictureBox2.Left = 0
        PictureBox2.Top = 0
        Timer1.Start()


    End Sub
    Private targetX As Integer = 302

    ' Animation speed (pixels per tick)
    Private stepSize As Integer = 5
    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        If PictureBox2.Left < targetX Then
            PictureBox2.Left += stepSize
            If PictureBox2.Left >= targetX Then
                PictureBox2.Left = targetX
                Timer1.Stop()
            End If
        ElseIf PictureBox2.Left > targetX Then
            PictureBox2.Left -= stepSize
            If PictureBox2.Left <= targetX Then
                PictureBox2.Left = targetX
                Timer1.Stop()
            End If
        End If

        ' Always keep Y = 0
        PictureBox2.Top = 0
    End Sub
    Private targetX2 As Integer = 0
    Private targetY2 As Integer = -1
    Private stepSize2 As Integer = 5
    Private Sub Timer2_Tick(sender As Object, e As EventArgs) Handles Timer2.Tick
        Dim reachedX As Boolean = False
        Dim reachedY As Boolean = False

        ' Move horizontally with clamping
        If PictureBox2.Left < targetX2 Then
            PictureBox2.Left = Math.Min(PictureBox2.Left + stepSize2, targetX2)
        ElseIf PictureBox2.Left > targetX2 Then
            PictureBox2.Left = Math.Max(PictureBox2.Left - stepSize2, targetX2)
        Else
            reachedX = True
        End If

        ' Move vertically with clamping
        If PictureBox2.Top < targetY2 Then
            PictureBox2.Top = Math.Min(PictureBox2.Top + stepSize2, targetY2)
        ElseIf PictureBox2.Top > targetY2 Then
            PictureBox2.Top = Math.Max(PictureBox2.Top - stepSize2, targetY2)
        Else
            reachedY = True
        End If

        ' Stop only when both axes are correct
        If reachedX AndAlso reachedY Then
            Timer2.Stop()
        End If
    End Sub

    Private Sub Guna2Button1_Click(sender As Object, e As EventArgs) Handles Guna2Button1.Click
        Timer2.Start()
        Guna2TextBox3.Text = ""
        Guna2TextBox4.Text = ""
        Guna2TextBox5.Text = ""
        Guna2TextBox6.Text = ""
        Panel1.Visible = False
    End Sub

    Private Sub Guna2Button2_Click(sender As Object, e As EventArgs) Handles Guna2Button2.Click

        Dim username = Guna2TextBox4.Text.Trim().ToUpper()
        Dim bestfriend = Guna2TextBox3.Text.Trim().ToUpper()
        Dim dreamjob = Guna2TextBox5.Text.Trim().ToUpper()
        Dim favfood = Guna2TextBox6.Text.Trim().ToUpper()

        If username = "" Or bestfriend = "" Or dreamjob = "" Or favfood = "" Then
            MessageBox.Show("PLEASE FILL IN ALL FIELDS.")
            Exit Sub
        End If

        Dim query As String =
        "SELECT COUNT(*) FROM USERS " &
        "WHERE USERNAME = @username " &
        "AND BESTFRIEND = @bestfriend " &
        "AND DREAM_JOB = @dreamjob " &
        "AND FAV_COFFEE = @favfood;"
        Using con As New SQLiteConnection(TAZZAS.connString)
            Using cmd As New SQLiteCommand(query, con)

                cmd.Parameters.AddWithValue("@username", username)
                cmd.Parameters.AddWithValue("@bestfriend", bestfriend)
                cmd.Parameters.AddWithValue("@dreamjob", dreamjob)
                cmd.Parameters.AddWithValue("@favfood", favfood)

                Try
                    con.Open()
                    Dim matchCount As Integer = Convert.ToInt32(cmd.ExecuteScalar())

                    If matchCount > 0 Then
                        ' Correct info
                        MessageBox.Show("All Questions Are Answered Correctly")
                        Panel1.Visible = True
                        Guna2Button3.Visible = True
                    Else
                        ' Wrong info
                        MessageBox.Show("INVALID INFORMATION. PLEASE TRY AGAIN.")

                        Guna2TextBox3.Text = ""
                        Guna2TextBox4.Text = ""
                        Guna2TextBox5.Text = ""
                        Guna2TextBox6.Text = ""
                    End If

                Catch ex As Exception
                    MessageBox.Show("ERROR: " & ex.Message)
                End Try

            End Using
        End Using

    End Sub

    Private Sub Guna2Button3_Click(sender As Object, e As EventArgs) Handles Guna2Button3.Click


        Dim newPass As String = Guna2TextBox7.Text.Trim()
        Dim rePass As String = Guna2TextBox8.Text.Trim()

        ' Check if empty
        If newPass = "" Or rePass = "" Then
            MessageBox.Show("Please enter a password in both fields.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Check if matching
        If newPass <> rePass Then
            MessageBox.Show("Passwords do not match!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' UPDATE ALL USERS’ PASSWORD (because you said "no user")
                Dim query As String = "UPDATE USERS SET PASSWORD=@pass;"

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@pass", newPass)

                    cmd.ExecuteNonQuery()
                    Guna2TextBox7.Text = ""
                    Guna2TextBox8.Text = ""

                    Guna2TextBox3.Text = ""
                    Guna2TextBox4.Text = ""
                    Guna2TextBox5.Text = ""
                    Guna2TextBox6.Text = ""

                    MessageBox.Show("Password updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try

    End Sub


    Private Sub Label6_Click(sender As Object, e As EventArgs) Handles Label6.Click
        Panel1.Visible = False
        Guna2Button3.Visible = False
    End Sub

    Private Sub Guna2TextBox2_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox2.TextChanged

    End Sub

    Private Sub Label8_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub LOGIN_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        Guna2TextBox20.Focus()
    End Sub

    Private scannedData As String = ""
    Private lastKeystroke As DateTime
    Private Sub LOGIN_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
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

    Private Sub Panel2_Paint(sender As Object, e As PaintEventArgs)

    End Sub

    Private Sub PictureBox2_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Label3_Click_1(sender As Object, e As EventArgs) Handles Label3.Click
        Me.Hide()
        CLEARFIELDS()
    End Sub

    Private Sub PictureBox2_Click_1(sender As Object, e As EventArgs) Handles PictureBox2.Click

    End Sub

    Private Sub GunaTextBox_KeyDown(sender As Object, e As KeyEventArgs) _
     Handles Guna2TextBox1.KeyDown, Guna2TextBox2.KeyDown, Guna2TextBox3.KeyDown, Guna2TextBox4.KeyDown, Guna2TextBox5.KeyDown,
             Guna2TextBox6.KeyDown, Guna2TextBox7.KeyDown, Guna2TextBox8.KeyDown, Guna2TextBox20.KeyDown

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True ' Prevent beep
            Me.SelectNextControl(sender, True, True, True, True) ' Move to next TextBox
        End If

    End Sub

    Private Sub LOG_KeyDown(sender As Object, e As KeyEventArgs) Handles LOG.KeyDown

    End Sub

    Private Sub LOGIN_KeyDown(sender As Object, e As KeyEventArgs) Handles MyBase.KeyDown
        If e.KeyCode = Keys.Enter Then
            LOG.PerformClick() ' Simulate click
            e.Handled = True
        End If
    End Sub
End Class
