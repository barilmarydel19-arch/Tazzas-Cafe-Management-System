Imports System.Data.SQLite
Imports System.IO
Imports System.Windows.Forms

Imports System.Security.Cryptography
Imports System.Text
Imports DocumentFormat.OpenXml.Presentation
Imports Guna.UI2.WinForms
Imports MessagingToolkit
Imports MessagingToolkit.QRCode.Codec


Public Class CREATEACC
    Dim QR As New QRCodeEncoder()

    Private Function HashPassword(password As String) As String
        Using sha256 As SHA256 = SHA256.Create()
            Dim bytes As Byte() = Encoding.UTF8.GetBytes(password)
            Dim hash As Byte() = sha256.ComputeHash(bytes)
            ' Convert hash bytes to hex string
            Dim sb As New StringBuilder()
            For Each b As Byte In hash
                sb.Append(b.ToString("x2"))
            Next
            Return sb.ToString()
        End Using
    End Function



    Public Sub LoadUsers()
        ' Define your connection string
        Using con As New SQLiteConnection(TAZZAS.connString)
            Try
                con.Open()

                ' SQL to get all users EXCEPT password
                Dim sql As String = "SELECT ID, USERNAME, BESTFRIEND, ROLE, DREAM_JOB, FAV_COFFEE, QR FROM USERS;"

                Dim da As New SQLiteDataAdapter(sql, con)
                Dim dt As New DataTable()
                da.Fill(dt)

                ' Bind the DataTable to DataGridView
                DataGridView1.DataSource = dt
                AddActionButtons()
                DataGridView1.AutoGenerateColumns = True

            Catch ex As Exception
                MessageBox.Show("Error: " & ex.Message)
            End Try
        End Using
    End Sub

    Private Sub AddActionButtons()
        If Not DataGridView1.Columns.Contains("Edit") Then
            Dim editButton As New DataGridViewButtonColumn()
            With editButton
                .HeaderText = "Action"
                .Text = "✎ Edit"
                .Name = "Edit"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.FromArgb(100, 149, 237)
                .DefaultCellStyle.ForeColor = Color.White
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            End With
            DataGridView1.Columns.Add(editButton)
        End If

        If Not DataGridView1.Columns.Contains("Delete") Then
            Dim deleteButton As New DataGridViewButtonColumn()
            With deleteButton
                .HeaderText = ""
                .Text = "🗑 Delete"
                .Name = "Delete"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.FromArgb(220, 53, 69)
                .DefaultCellStyle.ForeColor = Color.White
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            End With
            DataGridView1.Columns.Add(deleteButton)
        End If

        Dim last As Integer = DataGridView1.Columns.Count - 1
        DataGridView1.Columns("Delete").DisplayIndex = last
        DataGridView1.Columns("Edit").DisplayIndex = last - 1
    End Sub


    Private Sub DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellClick



        If e.RowIndex < 0 Then Exit Sub

        Dim selectedId As Integer =
        Convert.ToInt32(DataGridView1.Rows(e.RowIndex).Cells("id").Value)

        ' ===== EDIT BUTTON CLICK =====
        If DataGridView1.Columns(e.ColumnIndex).Name = "Edit" Then

            Username.Text = DataGridView1.Rows(e.RowIndex).Cells("username").Value.ToString()
            Password.Text = ""
            Bestfriend.Text = DataGridView1.Rows(e.RowIndex).Cells("bestfriend").Value.ToString()
            Role.Text = DataGridView1.Rows(e.RowIndex).Cells("role").Value.ToString()
            DreamJob.Text = DataGridView1.Rows(e.RowIndex).Cells("dream_job").Value.ToString()
            FavCoffee.Text = DataGridView1.Rows(e.RowIndex).Cells("fav_coffee").Value.ToString()

            Exit Sub
        End If

        ' ===== DELETE BUTTON CLICK =====
        If DataGridView1.Columns(e.ColumnIndex).Name = "Delete" Then

            Dim confirm = MessageBox.Show("Delete this user permanently?",
                                     "Confirm Delete",
                                     MessageBoxButtons.YesNo,
                                     MessageBoxIcon.Warning)

            If confirm = DialogResult.Yes Then
                Using con As New SQLite.SQLiteConnection(TAZZAS.connString)
                    con.Open()
                    Dim sql As String = "DELETE FROM USERS WHERE id = @id"

                    Using cmd As New SQLite.SQLiteCommand(sql, con)
                        cmd.Parameters.AddWithValue("@id", selectedId)
                        cmd.ExecuteNonQuery()
                    End Using
                End Using

                ClearFields()
                LoadUsers()    ' <-- refresh table
            End If

        End If
    End Sub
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

    Public Sub RecordAttendanceFromQRString(scannedQR As String)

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

                Using cmd As New SQLiteCommand(
             "SELECT USERNAME FROM USERS WHERE QRtext = @qr LIMIT 1;", con)

                    cmd.Parameters.AddWithValue("@qr", scannedQR)

                    Using r = cmd.ExecuteReader()
                        If r.Read() Then
                            username = r("USERNAME").ToString()
                        Else
                            MessageBox.Show("QR not registered!",
                                     "Not Found",
                                     MessageBoxButtons.OK,
                                     MessageBoxIcon.Error)
                            Exit Sub
                        End If
                    End Using
                End Using

                '-------------------------------------------
                ' DATE / TIME
                '-------------------------------------------
                Dim nowTime As DateTime = DateTime.Now
                Dim today As String = nowTime.ToString("yyyy-MM-dd")

                '-------------------------------------------
                ' CHECK TODAY COUNT
                '-------------------------------------------
                Dim todayCount As Integer

                Using cmd As New SQLiteCommand(
             "SELECT COUNT(*) FROM attendance_simple
              WHERE name=@name AND date=@date;", con)

                    cmd.Parameters.AddWithValue("@name", username)
                    cmd.Parameters.AddWithValue("@date", today)

                    todayCount = Convert.ToInt32(cmd.ExecuteScalar())
                End Using

                '-------------------------------------------
                ' TIME IN / TIME OUT
                '-------------------------------------------
                Dim attendanceType As String
                Dim status As String

                Dim timeOnly As TimeSpan = nowTime.TimeOfDay
                Dim officialIn As New TimeSpan(8, 0, 0)
                Dim earliestOut As New TimeSpan(8, 1, 0)
                Dim latestOut As New TimeSpan(20, 0, 0)

                If todayCount = 0 Then
                    attendanceType = "TIME IN"
                    status = If(timeOnly <= officialIn, "Not Late", "Late")

                ElseIf todayCount = 1 Then
                    If timeOnly < earliestOut OrElse timeOnly > latestOut Then
                        MessageBox.Show(
                     "TIME OUT allowed only from 8:01 AM to 8:00 PM.",
                     "Invalid Time",
                     MessageBoxButtons.OK,
                     MessageBoxIcon.Warning)
                        Exit Sub
                    End If

                    attendanceType = "TIME OUT"

                    ' Reuse TIME IN status
                    Using cmd As New SQLiteCommand(
                 "SELECT status FROM attendance_simple
                  WHERE name=@name AND date=@date
                  ORDER BY attendance_id ASC LIMIT 1;", con)

                        cmd.Parameters.AddWithValue("@name", username)
                        cmd.Parameters.AddWithValue("@date", today)

                        status = "Complete"
                    End Using

                Else
                    ClearFields()


                    Exit Sub
                End If

                '-------------------------------------------
                ' INSERT
                '-------------------------------------------
                Using cmd As New SQLiteCommand(
             "INSERT INTO attendance_simple
              (date, name, time, timestamp, status)
              VALUES (@date, @name, @time, @timestamp, @status);", con)

                    cmd.Parameters.AddWithValue("@date", today)
                    cmd.Parameters.AddWithValue("@name", username)
                    cmd.Parameters.AddWithValue("@time", nowTime.ToString("HH:mm"))
                    cmd.Parameters.AddWithValue("@timestamp", attendanceType)
                    cmd.Parameters.AddWithValue("@status", status)

                    cmd.ExecuteNonQuery()
                End Using
                ClearFields()
                MessageBox.Show(
             "Attendance Recorded" & vbCrLf &
             "Name: " & username & vbCrLf &
             "Type: " & attendanceType & vbCrLf &
             "Status: " & status & vbCrLf &
             "Time: " & nowTime.ToString("hh:mm tt"),
             "Success",
             MessageBoxButtons.OK,
             MessageBoxIcon.Information)

            End Using

            ClearFields()



        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message,
                     "Error",
                     MessageBoxButtons.OK,
                     MessageBoxIcon.Error)

        End Try
    End Sub




    Private Sub CREATEACC_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.KeyPreview = True
        ' 1. Initialize DB and tables FIRST
        InitializeAttendanceDB()
        Guna2TextBox20.Focus()

        QR.QRCodeVersion = 0
        QR.QRCodeErrorCorrect = QRCodeEncoder.ERROR_CORRECTION.L
        QR.QRCodeScale = 4
        With DataGridView1

            ' General appearance
            .BackgroundColor = Color.White
            .BorderStyle = BorderStyle.FixedSingle
            .GridColor = Color.FromArgb(210, 210, 230)
            .CellBorderStyle = DataGridViewCellBorderStyle.Single
            .RowTemplate.Height = 36    ' smaller height, ~32 to 36 pixels for square button look
            .RowHeadersVisible = False
            .AllowUserToAddRows = False
            .AllowUserToResizeRows = False
            .AllowUserToResizeColumns = False
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .MultiSelect = False
            .ReadOnly = True

            .EnableHeadersVisualStyles = False
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None  ' Use fixed widths for buttons
            .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None

            ' Header style
            .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
            .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
            .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
            .ColumnHeadersHeight = 45
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing

            ' Cell style
            .DefaultCellStyle.BackColor = Color.White
            .DefaultCellStyle.ForeColor = Color.Black
            .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
            .DefaultCellStyle.SelectionForeColor = Color.Black
            .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter

            ' === ADD BUTTON COLUMNS ===
            If Not .Columns.Contains("Edit") Then
                Dim btnEdit As New DataGridViewButtonColumn()
                With btnEdit
                    .Name = "Edit"
                    .HeaderText = "Edit"
                    .Text = "✎"  ' Just the pencil icon, no text
                    .UseColumnTextForButtonValue = True
                    .Width = 36     ' Small fixed width for square button
                    .FlatStyle = FlatStyle.Flat
                    .DefaultCellStyle.BackColor = Color.White
                    .DefaultCellStyle.ForeColor = Color.Black
                    .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                End With
                .Columns.Add(btnEdit)
            End If

            If Not .Columns.Contains("Delete") Then
                Dim btnDelete As New DataGridViewButtonColumn()
                With btnDelete
                    .Name = "Delete"
                    .HeaderText = "Delete"
                    .Text = "🗑"  ' Just the trashcan icon, no text
                    .UseColumnTextForButtonValue = True
                    .Width = 36     ' Small fixed width for square button
                    .FlatStyle = FlatStyle.Flat
                    .DefaultCellStyle.BackColor = Color.FromArgb(235, 64, 52)  ' Red
                    .DefaultCellStyle.ForeColor = Color.White
                    .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                End With
                .Columns.Add(btnDelete)
            End If

            ' Position Edit and Delete at the end
            Dim lastIndex As Integer = .Columns.Count - 1
            .Columns("Delete").DisplayIndex = lastIndex
            .Columns("Edit").DisplayIndex = lastIndex - 1

        End With



        AddActionButtons()

        LoadUsers()

    End Sub

    Private Sub Guna2TextBox1_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox1.TextChanged
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim keyword As String = "%" & Guna2TextBox1.Text & "%"

                Dim sql As String =
                "SELECT id, username, password, bestfriend, role, dream_job, fav_coffee
                 FROM USERS
                 WHERE username LIKE @key
                    OR bestfriend LIKE @key
                    OR role LIKE @key
                    OR dream_job LIKE @key
                    OR fav_coffee LIKE @key
                 ORDER BY id DESC;"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@key", keyword)

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        DataGridView1.DataSource = dt
                    End Using
                End Using
            End Using
            With DataGridView1

                ' General appearance
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .GridColor = Color.FromArgb(210, 210, 230)
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .RowTemplate.Height = 36    ' smaller height, ~32 to 36 pixels for square button look
                .RowHeadersVisible = False
                .AllowUserToAddRows = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .MultiSelect = False
                .ReadOnly = True

                .EnableHeadersVisualStyles = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None  ' Use fixed widths for buttons
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None

                ' Header style
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing

                ' Cell style
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter

                ' === ADD BUTTON COLUMNS ===
                If Not .Columns.Contains("Edit") Then
                    Dim btnEdit As New DataGridViewButtonColumn()
                    With btnEdit
                        .Name = "Edit"
                        .HeaderText = "Edit"
                        .Text = "✎"  ' Just the pencil icon, no text
                        .UseColumnTextForButtonValue = True
                        .Width = 36     ' Small fixed width for square button
                        .FlatStyle = FlatStyle.Flat
                        .DefaultCellStyle.BackColor = Color.Gray
                        .DefaultCellStyle.ForeColor = Color.White
                        .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                    End With
                    .Columns.Add(btnEdit)
                End If

                If Not .Columns.Contains("Delete") Then
                    Dim btnDelete As New DataGridViewButtonColumn()
                    With btnDelete
                        .Name = "Delete"
                        .HeaderText = "Delete"
                        .Text = "🗑"  ' Just the trashcan icon, no text
                        .UseColumnTextForButtonValue = True
                        .Width = 36     ' Small fixed width for square button
                        .FlatStyle = FlatStyle.Flat
                        .DefaultCellStyle.BackColor = Color.FromArgb(235, 64, 52)  ' Red
                        .DefaultCellStyle.ForeColor = Color.White
                        .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                    End With
                    .Columns.Add(btnDelete)
                End If

                ' Position Edit and Delete at the end
                Dim lastIndex As Integer = .Columns.Count - 1
                .Columns("Delete").DisplayIndex = lastIndex
                .Columns("Edit").DisplayIndex = lastIndex - 1

            End With

        Catch ex As Exception
            MessageBox.Show("Search Error: " & ex.Message)
        End Try
    End Sub

    Private Sub ClearFields()
        Username.Text = ""
        Password.Text = ""
        Bestfriend.Text = ""
        Role.Text = ""
        DreamJob.Text = ""
        FavCoffee.Text = ""
    End Sub






    Private Sub DataGridView1_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs) Handles DataGridView1.CellFormatting

    End Sub

    Private Sub Guna2Button22_Click(sender As Object, e As EventArgs) Handles Guna2Button22.Click

        Dim strUsername = Username.Text.Trim
        Dim strPassword = Password.Text.Trim
        Dim strBestFriend = Bestfriend.Text.Trim
        Dim strRole = Role.Text.Trim
        Dim strDreamJob = DreamJob.Text.Trim
        Dim strFavCoffee = FavCoffee.Text.Trim

        ' Validate required fields
        If strUsername = "" Or strPassword = "" Or strBestFriend = "" Or strRole = "" Then
            MessageBox.Show("Please fill in Username, Password, Bestfriend, and Role.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Using con As New SQLiteConnection(connString)
            con.Open()

            ' 1️⃣ Check for duplicate username
            Dim checkSql As String = "SELECT COUNT(*) FROM USERS WHERE USERNAME = @username"
            Using checkCmd As New SQLiteCommand(checkSql, con)
                checkCmd.Parameters.AddWithValue("@username", strUsername)
                Dim count As Integer = Convert.ToInt32(checkCmd.ExecuteScalar())
                If count > 0 Then
                    MessageBox.Show("A user with this username already exists. Please choose a different username.", "Duplicate Username", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If
            End Using

            If strRole <> "ADMIN" AndAlso strRole <> "EMPLOYEE" AndAlso strRole <> "CASHIER" Then
                MessageBox.Show("Invalid Role! Only ADMIN, EMPLOYEE, or CASHIER are allowed.", "Invalid Role", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            '====================== GENERATE QR IMAGE ======================
            Dim qrImg As Image
            Try
                qrImg = QR.Encode(strUsername) 'Use MessagingToolkit QR
                qrImg = ResizeImage(qrImg, PictureBox1.Width, PictureBox1.Height)
                PictureBox1.BackgroundImage = qrImg
            Catch ex As Exception
                PictureBox1.BackgroundImage = Nothing
                MessageBox.Show("QR generation failed: " & ex.Message, "QR Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End Try

            'Convert QR image to byte array for DB
            Dim qrBytes As Byte() = ImageToBytes(qrImg)
            '===============================================================

            ' 2️⃣ Insert user
            Dim sql As String = "INSERT INTO USERS " &
                            "(USERNAME, PASSWORD, BESTFRIEND, ROLE, DREAM_JOB, FAV_COFFEE, QRtext, QR) " &
                            "VALUES (@username, @password, @bestFriend, @role, @dreamJob, @favCoffee, @QRtext, @QR)"

            Using cmd As New SQLiteCommand(sql, con)
                cmd.Parameters.AddWithValue("@username", strUsername)
                cmd.Parameters.AddWithValue("@password", strPassword)
                cmd.Parameters.AddWithValue("@bestFriend", strBestFriend)
                cmd.Parameters.AddWithValue("@role", strRole)
                cmd.Parameters.AddWithValue("@dreamJob", strDreamJob)
                cmd.Parameters.AddWithValue("@favCoffee", strFavCoffee)
                cmd.Parameters.AddWithValue("@QRtext", strUsername)
                cmd.Parameters.Add("@QR", DbType.Binary).Value = qrBytes

                cmd.ExecuteNonQuery()
            End Using

        End Using

        ' 3️⃣ Refresh UI
        Try
            ClearFields()
            LoadUsers()
            MessageBox.Show("User added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            MessageBox.Show("Error updating UI: " & ex.Message, "UI Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub



    Private Function ImageToBytes(img As Image) As Byte()
        Using ms As New IO.MemoryStream()
            img.Save(ms, Imaging.ImageFormat.Png)
            Return ms.ToArray()
        End Using
    End Function

    Private Sub Guna2Button19_Click(sender As Object, e As EventArgs) Handles Guna2Button19.Click

        ' 1️⃣ Validate required fields
        If String.IsNullOrWhiteSpace(Username.Text) OrElse
       String.IsNullOrWhiteSpace(Password.Text) OrElse
       String.IsNullOrWhiteSpace(Bestfriend.Text) OrElse
       String.IsNullOrWhiteSpace(Role.Text) Then

            MessageBox.Show("Please fill in Username, Password, Bestfriend, and Role.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' 2️⃣ Check if user exists before update
                Dim checkSql As String = "SELECT COUNT(*) FROM USERS WHERE USERNAME=@username"
                Using checkCmd As New SQLiteCommand(checkSql, con)
                    checkCmd.Parameters.AddWithValue("@username", Username.Text.Trim())
                    Dim count As Integer = Convert.ToInt32(checkCmd.ExecuteScalar())
                    If count = 0 Then
                        MessageBox.Show("This username does not exist. Cannot update.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Exit Sub
                    End If
                End Using

                '====================== GENERATE QR IMAGE ======================
                Dim qrImg As Image
                Try
                    qrImg = QR.Encode(Username.Text.Trim())   ' Generate QR from username
                    qrImg = ResizeImage(qrImg, PictureBox1.Width, PictureBox1.Height)
                    PictureBox1.BackgroundImage = qrImg
                Catch ex As Exception
                    PictureBox1.BackgroundImage = Nothing
                    MessageBox.Show("QR generation failed: " & ex.Message, "QR Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    Exit Sub
                End Try

                ' Convert QR image to byte array for DB
                Dim qrBytes = ImageToBytes(qrImg)
                '===============================================================

                ' 3️⃣ Update SQL statement
                Dim sql As String = "UPDATE USERS SET 
                                 PASSWORD=@password, 
                                 BESTFRIEND=@bestfriend, 
                                 ROLE=@role, 
                                 DREAM_JOB=@dream_job, 
                                 FAV_COFFEE=@fav_coffee, 
                                 QR=@qr, 
                                 QRtext=@QRtext 
                                 WHERE USERNAME=@username"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@username", Username.Text.Trim())
                    cmd.Parameters.AddWithValue("@password", Password.Text.Trim())
                    cmd.Parameters.AddWithValue("@bestfriend", Bestfriend.Text.Trim())
                    cmd.Parameters.AddWithValue("@role", Role.Text.Trim())
                    cmd.Parameters.AddWithValue("@dream_job", DreamJob.Text.Trim())
                    cmd.Parameters.AddWithValue("@fav_coffee", FavCoffee.Text.Trim())
                    cmd.Parameters.AddWithValue("@QRtext", Username.Text.Trim())
                    cmd.Parameters.Add("@qr", DbType.Binary).Value = qrBytes

                    Dim rowsAffected = cmd.ExecuteNonQuery()

                    If rowsAffected > 0 Then
                        MessageBox.Show("User updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                        ClearFields()          ' Clear the textboxes
                        LoadUsers()            ' Refresh DataGridView
                    Else
                        MessageBox.Show("Update failed.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    End If
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error updating user: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub





    Private Sub Label2_Click(sender As Object, e As EventArgs) Handles Label2.Click
        Me.Hide()
        ClearFields()
    End Sub

    Private Sub DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellContentClick

    End Sub

    Private Sub Username_TextChanged(sender As Object, e As EventArgs) Handles Username.TextChanged
        Try
            If Username.Text.Trim() = "" Then
                PictureBox1.BackgroundImage = Nothing
                Exit Sub
            End If

            'Generate QR
            Dim qrImage As Image = QR.Encode(Username.Text)

            'Resize QR to fit PictureBox
            Dim resized As Image = ResizeImage(qrImage, PictureBox1.Width, PictureBox1.Height)

            PictureBox1.BackgroundImage = resized

        Catch ex As Exception
            PictureBox1.BackgroundImage = Nothing
        End Try
    End Sub


    Private Function ResizeImage(img As Image, w As Integer, h As Integer) As Image
        Dim bmp As New Bitmap(w, h)
        Using g = Graphics.FromImage(bmp)
            g.InterpolationMode = Drawing2D.InterpolationMode.HighQualityBicubic
            g.DrawImage(img, 0, 0, w, h)
        End Using
        Return bmp
    End Function

    Private Sub Guna2Button1_Click(sender As Object, e As EventArgs) Handles Guna2Button1.Click
        If PictureBox1.BackgroundImage Is Nothing Then
            MessageBox.Show("No QR code available to download!")
            Exit Sub
        End If

        'Open SaveFileDialog
        Using sfd As New SaveFileDialog()
            sfd.Filter = "PNG Image|*.png"
            sfd.Title = "Save QR Code"
            sfd.FileName = Username.Text.Trim() & "_QR.png" 'Default filename

            If sfd.ShowDialog() = DialogResult.OK Then
                Try
                    'Save the QR code as PNG
                    PictureBox1.BackgroundImage.Save(sfd.FileName, Imaging.ImageFormat.Png)
                    MessageBox.Show("QR code saved successfully!")
                Catch ex As Exception
                    MessageBox.Show("Error saving QR code: " & ex.Message)
                End Try
            End If
        End Using
    End Sub

    Private Sub CREATEACC_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        Guna2TextBox20.Focus()
    End Sub
    Private scannedData As String = ""
    Private lastKeystroke As DateTime
    Private Sub CREATEACC_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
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

End Class