Imports System.Data.SQLite
Imports System.IO
Imports System.Text
Imports Guna.UI2.WinForms


Public Class CASHIER

    Private promptedTimes As New HashSet(Of String)




    Dim cartTable As New DataTable()


    ' --- Helper Classes ---
    Public Class ProductTag
        Public Property SizeText As String
        Public Property SKU As String '
        Public Property ProductName As String
        Public Property BasePrice As Decimal
        Public Property SizeBox As ComboBox
        Public Property AddOnCheckedList As CheckedListBox
    End Class

    Private Class AddOnItem
        Public Property Name As String
        Public Property Price As Decimal
        Public Property Status As String   '
        Public Overrides Function ToString() As String
            Return $"{Name.PadRight(15)} ₱{Price:N2}"
        End Function
    End Class

    ' --- Load Add-On Items from Database ---
    Private Function LoadAddOnItems() As List(Of AddOnItem)
        Dim addOns As New List(Of AddOnItem)

        Try
            Using con As New System.Data.SQLite.SQLiteConnection(TAZZAS.connString)
                con.Open()

                Using cmd As New System.Data.SQLite.SQLiteCommand("SELECT adds_on,status, price FROM ads_on", con)
                    Using reader As System.Data.SQLite.SQLiteDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            addOns.Add(New AddOnItem With {
                            .Name = reader("adds_on").ToString(),
                            .Price = Convert.ToDecimal(reader("price")),
                            .Status = reader("status").ToString()
                        })
                        End While
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading add-on items: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        Return addOns
    End Function


    ' --- Load Products and Create Product Cards ---
    ' --- Load All Products from all_Products Table ---
    Private Sub LoadAllProducts(Optional ByVal searchTerm As String = "")
        FlowLayoutPanel1.Controls.Clear()

        ' Load add-ons from SQLite
        Dim addOnList As List(Of AddOnItem) = LoadAddOnItems()

        ' Updated query: include STATUS
        Dim sqlQuery As String = "
        SELECT ProductName, Size, Price, Category, image, status
        FROM all_Products
        WHERE ProductName IS NOT NULL
    "

        If Not String.IsNullOrWhiteSpace(searchTerm) Then
            sqlQuery &= " AND ProductName LIKE @searchTerm"
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                Using cmd As New SQLiteCommand(sqlQuery, con)

                    If Not String.IsNullOrWhiteSpace(searchTerm) Then
                        cmd.Parameters.AddWithValue("@searchTerm", "%" & searchTerm & "%")
                    End If

                    con.Open()

                    Using reader As SQLiteDataReader = cmd.ExecuteReader()

                        While reader.Read()
                            ' CARD CONTAINER
                            Dim card As New Panel() With {
                                .Width = 193,
                                .Height = 327,
                                .BackColor = Color.WhiteSmoke,
                                .Margin = New Padding(5)
                            }

                            Dim radius As Integer = 10
                            Dim borderColor As Color = Color.Black
                            Dim borderSize As Integer = 2

                            ' Apply rounded corners
                            AddHandler card.Resize, Sub()
                                                        Dim rect As New Rectangle(0, 0, card.Width, card.Height)
                                                        Dim path As New Drawing2D.GraphicsPath()

                                                        path.AddArc(rect.X, rect.Y, radius, radius, 180, 90)
                                                        path.AddArc(rect.Right - radius, rect.Y, radius, radius, 270, 90)
                                                        path.AddArc(rect.Right - radius, rect.Bottom - radius, radius, radius, 0, 90)
                                                        path.AddArc(rect.X, rect.Bottom - radius, radius, radius, 90, 90)
                                                        path.CloseFigure()

                                                        card.Region = New Region(path)
                                                    End Sub

                            ' Draw border
                            AddHandler card.Paint, Sub(sender, e)
                                                       e.Graphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias

                                                       Dim rect As New Rectangle(
                                                       borderSize \ 2,
                                                       borderSize \ 2,
                                                       card.Width - borderSize - 1,
                                                       card.Height - borderSize - 1
                                                   )

                                                       Dim path As New Drawing2D.GraphicsPath()
                                                       path.AddArc(rect.X, rect.Y, radius, radius, 180, 90)
                                                       path.AddArc(rect.Right - radius, rect.Y, radius, radius, 270, 90)
                                                       path.AddArc(rect.Right - radius, rect.Bottom - radius, radius, radius, 0, 90)
                                                       path.AddArc(rect.X, rect.Bottom - radius, radius, radius, 90, 90)
                                                       path.CloseFigure()

                                                       Using pen As New Pen(borderColor, borderSize)
                                                           e.Graphics.DrawPath(pen, path)
                                                       End Using
                                                   End Sub




                            ' PRODUCT IMAGE
                            Dim pic As New PictureBox() With {
                            .Width = 167,
                            .Height = 120,
                            .Top = 10,
                            .Left = 12,
                            .SizeMode = PictureBoxSizeMode.StretchImage
                        }

                            If Not IsDBNull(reader("image")) Then
                                Dim imgData As Byte() = DirectCast(reader("image"), Byte())
                                Using ms As New IO.MemoryStream(imgData)
                                    pic.Image = Image.FromStream(ms)
                                End Using
                            End If

                            ' PRODUCT NAME

                            Dim lblName As New Label() With {
                            .Text = reader("ProductName").ToString(),
                            .Top = 135,
                            .Left = 12,
                            .Width = 160,
                            .Font = New Font("Poppins", 12, FontStyle.Bold),
                            .TextAlign = ContentAlignment.MiddleCenter
                        }

                            ' SIZE LABEL (replaces ComboBox)
                            Dim lblSize As New Label() With {
                            .Text = reader("Size").ToString(),
                            .Top = 166,
                            .Left = 12,
                            .Width = 200,
                            .Height = 20,
                            .Font = New Font("Poppins", 10, FontStyle.Regular),
                            .ForeColor = Color.Gray,
                            .AutoSize = False
                            }
                            lblSize.MaximumSize = New Size(160, 55)
                            lblSize.AutoEllipsis = True

                            ' PRICE
                            Dim basePrice As Decimal = Convert.ToDecimal(reader("Price"))
                            Dim lblPrice As New Label() With {
                            .Text = "₱" & basePrice.ToString("N2"),
                            .Top = 190,
                            .Left = 10,
                            .Width = 160,
                            .ForeColor = Color.DimGray,
                            .Font = New Font("Poppins", 12, FontStyle.Bold)
                        }


                            ' --- Setup CheckedListBox ---
                            ' Assuming addOnList is your list of AddOnItem objects
                            ' --- CheckedListBox for Add-Ons ---
                            ' Use the new subclass instead of normal CheckedListBox
                            Dim chkAddOns As New CheckedListBoxEx() With {
     .Width = 173,
     .Height = 70,
     .Top = 215,
     .Left = 10,
     .CheckOnClick = True,
     .Font = New Font("Consolas", 8, FontStyle.Regular),
     .DrawMode = DrawMode.OwnerDrawFixed
 }

                            ' Track enabled/disabled items
                            For Each item As AddOnItem In addOnList
                                Dim index As Integer = chkAddOns.Items.Add(item, False)
                                chkAddOns.EnabledItems(index) = (item.Status.Trim() <> "Not Available")
                            Next

                            ' --- UNCHECK ALL ITEMS (Reset) ---
                            For i As Integer = 0 To chkAddOns.Items.Count - 1
                                chkAddOns.SetItemChecked(i, False)
                            Next

                            ' Owner-draw to color items
                            AddHandler chkAddOns.DrawItem, Sub(sender, e)
                                                               e.DrawBackground()
                                                               If e.Index >= 0 Then
                                                                   Dim enabled As Boolean = True
                                                                   chkAddOns.EnabledItems.TryGetValue(e.Index, enabled)

                                                                   Dim textColor As Color = If(enabled, Color.Black, Color.Red)

                                                                   TextRenderer.DrawText(e.Graphics,
                                                                                         chkAddOns.Items(e.Index).ToString(),
                                                                                         chkAddOns.Font,
                                                                                         e.Bounds,
                                                                                         textColor,
                                                                                         TextFormatFlags.Left)
                                                               End If
                                                               e.DrawFocusRectangle()
                                                           End Sub




                            ' ADD BUTTON
                            Dim btnAdd As New Button() With {
                            .Text = "Add",
                            .Top = 287,
                            .Width = 130,
                            .Height = 30,
                            .Left = 30,
                            .FlatStyle = FlatStyle.Flat,
                            .Font = New Font("Poppins", 11, FontStyle.Bold)
                        }
                            btnAdd.FlatAppearance.BorderSize = 0 ' Remove default border

                            ' ADD TO FORM
                            Me.Controls.Add(btnAdd)

                            ' ENABLE / DISABLE based on STATUS
                            Dim status As String = reader("status").ToString().Trim().ToUpper()

                            If status = "OUT OF STOCK" Then
                                btnAdd.Enabled = False
                                btnAdd.BackColor = Color.LightGray
                                btnAdd.ForeColor = Color.White
                            Else
                                btnAdd.Enabled = True
                                btnAdd.BackColor = Color.Black
                                btnAdd.ForeColor = Color.White
                            End If

                            ' Pass product data using Tag
                            btnAdd.Tag = New ProductTag With {
                            .SKU = "",
                            .ProductName = reader("ProductName").ToString(),
                            .BasePrice = basePrice,
                            .SizeText = lblSize.Text,
                            .AddOnCheckedList = chkAddOns
                        }

                            AddHandler btnAdd.Click, AddressOf AddToCart_Click

                            ' ADD CONTROLS TO CARD
                            card.Controls.Add(pic)
                            card.Controls.Add(lblName)
                            card.Controls.Add(lblSize)
                            card.Controls.Add(lblPrice)
                            card.Controls.Add(chkAddOns)
                            card.Controls.Add(btnAdd)

                            ' ADD CARD TO LAYOUT
                            FlowLayoutPanel1.Controls.Add(card)

                        End While

                    End Using
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading products: " & ex.Message)
        End Try
    End Sub




    ' --- Add to Cart Handler for Multiple Add-Ons ---
    Private Sub AddToCart_Click(sender As Object, e As EventArgs)


        Dim btn As Button = TryCast(sender, Button)
        Dim tag As ProductTag = TryCast(btn.Tag, ProductTag)

        If tag Is Nothing Then
            MessageBox.Show("Invalid button tag data.")
            Return
        End If

        Dim selectedSize As String = tag.SizeText
        If String.IsNullOrWhiteSpace(selectedSize) Then
            MessageBox.Show("Size is missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If


        ' --- Multiple Add-Ons ---
        Dim selectedAddOns = tag.AddOnCheckedList.CheckedItems.Cast(Of AddOnItem).ToList()
        Dim addOnNames As String = If(selectedAddOns.Count > 0, String.Join(", ", selectedAddOns.Select(Function(a) a.Name)), "None")
        Dim addOnTotalPrice As Decimal = selectedAddOns.Sum(Function(a) a.Price)

        ' --- Compute Total Price ---
        Dim totalPrice As Decimal = tag.BasePrice + addOnTotalPrice

        ' --- Ensure Cart Columns Exist ---
        If Not cartTable.Columns.Contains("AddOn") Then cartTable.Columns.Add("AddOn", GetType(String))
        If Not cartTable.Columns.Contains("AddOnPrice") Then cartTable.Columns.Add("AddOnPrice", GetType(Decimal))

        ' Check if same product + size + addons already exists
        Dim existingRow = cartTable.AsEnumerable().FirstOrDefault(Function(r) _
        r.Field(Of String)("product_name") = tag.ProductName AndAlso
        r.Field(Of String)("Size") = selectedSize AndAlso
        r.Field(Of String)("AddOn") = addOnNames)

        If existingRow IsNot Nothing Then
            existingRow("Quantity") = existingRow.Field(Of Integer)("Quantity") + 1
            existingRow("Total") = (existingRow.Field(Of Decimal)("Price") + existingRow.Field(Of Decimal)("AddOnPrice")) *
                               existingRow.Field(Of Integer)("Quantity")
        Else
            Dim newRow As DataRow = cartTable.NewRow()
            newRow("sku") = ""
            newRow("product_name") = tag.ProductName              ' IMPORTANT! Now unit = size
            newRow("Size") = selectedSize
            newRow("AddOn") = addOnNames
            newRow("Price") = tag.BasePrice
            newRow("AddOnPrice") = addOnTotalPrice
            newRow("Quantity") = 1
            newRow("Total") = totalPrice
            cartTable.Rows.Add(newRow)
        End If

        Guna2DataGridView1.DataSource = cartTable
        Guna2DataGridView1.Refresh()
        StyleCartGrid()

        UpdateTotalLabel()

        MessageBox.Show(
        $"Added: {tag.ProductName}" & vbCrLf &
        $"Size: {selectedSize}" & vbCrLf &
        $"Add-Ons: {addOnNames}" & vbCrLf &
        $"Base Price: ₱{tag.BasePrice:N2}" & vbCrLf &
        $"Add-On Price: ₱{addOnTotalPrice:N2}" & vbCrLf &
        $"----------------------------" & vbCrLf &
        $"Total: ₱{totalPrice:N2}",
        "Added to Cart",
        MessageBoxButtons.OK,
        MessageBoxIcon.Information
    )

    End Sub

    Private Sub CheckPettyCashReminder()
        Dim today As Date = DateTime.Today

        ' Get the cashier name from login textbox
        Dim cashierName As String = LOGIN.Guna2TextBox1.Text.Trim()

        ' Dictionary to hold the reminder time(s) for THIS cashier only
        Dim reminderTimes As New Dictionary(Of String, DateTime)

        ' Assign reminder times based on cashier
        If cashierName.Equals("Cashier1", StringComparison.OrdinalIgnoreCase) Then
            reminderTimes.Add("8 AM", today.AddHours(8))         ' 8 AM

        ElseIf cashierName.Equals("Cashier2", StringComparison.OrdinalIgnoreCase) Then
            reminderTimes.Add("1 PM", today.AddHours(13))        ' 1 PM

        Else
            MessageBox.Show("Unknown cashier. No petty cash reminders loaded.", "Warning",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Using conn As New SQLiteConnection(TAZZAS.connString)
            conn.Open()

            For Each kvp In reminderTimes
                Dim label As String = kvp.Key
                Dim reminderTime As DateTime = kvp.Value

                Dim sql As String = "SELECT COUNT(*) FROM PettyCash WHERE DateAdded >= @start AND DateAdded < @end"
                Using cmd As New SQLiteCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@start", reminderTime)
                    cmd.Parameters.AddWithValue("@end", reminderTime.AddHours(1))

                    Dim count As Integer = Convert.ToInt32(cmd.ExecuteScalar())

                    If count = 0 AndAlso Not promptedTimes.Contains(label) Then
                        promptedTimes.Add(label)

                        Dim input As String = ""
                        Dim valid As Boolean = False

                        While Not valid
                            input = InputBox($"Enter petty cash amount for {label}:", "Petty Cash Entry")

                            If String.IsNullOrWhiteSpace(input) Then
                                MessageBox.Show("You must enter a petty cash amount.", "Warning",
                                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
                                Continue While
                            End If

                            If Decimal.TryParse(input, Nothing) Then
                                valid = True
                                SavePettyCash(input, $"Auto entry for {label}", reminderTime, cashierName)
                            Else
                                MessageBox.Show("Invalid amount entered. Please enter a numeric value.",
                                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                            End If
                        End While
                    End If

                End Using
            Next
        End Using
    End Sub



    Private Sub SavePettyCash(amount As String, Optional description As String = "", Optional entryDate As Date = Nothing, Optional cashierName As String = "")
        If entryDate = Nothing Then entryDate = DateTime.Now

        Using conn As New SQLiteConnection(TAZZAS.connString)
            conn.Open()
            Dim sql As String = "INSERT INTO PettyCash (Amount, Description, CashierName, DateAdded) VALUES (@amount, @desc, @cashier, @date)"
            Using cmd As New SQLiteCommand(sql, conn)
                cmd.Parameters.AddWithValue("@amount", amount)
                cmd.Parameters.AddWithValue("@desc", description)
                cmd.Parameters.AddWithValue("@cashier", cashierName)
                cmd.Parameters.AddWithValue("@date", entryDate)
                cmd.ExecuteNonQuery()
            End Using
        End Using

        MessageBox.Show("Petty cash entry saved successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub




    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        CheckPettyCashReminder()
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
                    Guna2TextBox10.Text = ""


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
                Guna2TextBox10.Text = ""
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

            Guna2TextBox10.Text = ""



        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message,
                     "Error",
                     MessageBoxButtons.OK,
                     MessageBoxIcon.Error)

        End Try
    End Sub


    ' --- Form Load ---
    Private Sub CASHIER_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Guna2DateTimePicker1.Value = DateTime.Now
        Guna2TextBox9.Text = Label5.Text
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
        Me.KeyPreview = True
        ' 1. Initialize DB and tables FIRST
        InitializeAttendanceDB()
        Guna2TextBox20.Focus()
        Timer1.Interval = 60000 ' 1 minute
        Timer1.Enabled = True
        CheckPettyCashReminder() ' optional: run immediately on load
        LoadNextTransactionNo()
        Guna2ComboBox1.Items.Clear()
        Guna2ComboBox1.Items.Add("Cash")
        Guna2ComboBox1.Items.Add("Gcash")
        Guna2ComboBox1.SelectedIndex = 0
        ' Setup cart table
        cartTable.Columns.Add("sku", GetType(String)) ' ✅ string for alphanumeric SKUs
        cartTable.Columns.Add("product_name", GetType(String))
        cartTable.Columns.Add("Size", GetType(String))
        cartTable.Columns.Add("Price", GetType(Decimal))
        cartTable.Columns.Add("Quantity", GetType(Integer))
        cartTable.Columns.Add("Total", GetType(Decimal))

        Guna2DataGridView1.DataSource = cartTable
        LoadAllProducts()
    End Sub

    ' --- Style cart DataGridView ---
    Private Sub StyleCartGrid()
        With Guna2DataGridView1
            .AutoGenerateColumns = True
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            ' Header styling
            .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10, FontStyle.Bold)
            .ColumnHeadersDefaultCellStyle.BackColor = Color.White
            .ColumnHeadersDefaultCellStyle.ForeColor = Color.Black
            .EnableHeadersVisualStyles = False

            ' Row styling
            .DefaultCellStyle.Font = New Font("Segoe UI", 10, FontStyle.Regular)
            .DefaultCellStyle.ForeColor = Color.Black
            .DefaultCellStyle.BackColor = Color.White
            .AlternatingRowsDefaultCellStyle.BackColor = Color.LightGray
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .GridColor = Color.LightGray
            .RowHeadersVisible = False

            ' Alignment for numeric columns
            For Each col As DataGridViewColumn In .Columns
                If col.Name = "Price" Or col.Name = "AddOnPrice" Or col.Name = "Total" Or col.Name = "Quantity" Then
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                End If
            Next

            ' Add Plus and Minus buttons if not already added
            If Not .Columns.Contains("Increase") Then
                Dim btnPlus As New DataGridViewButtonColumn()
                btnPlus.Name = "Increase"
                btnPlus.HeaderText = "+"
                btnPlus.Text = "+"
                btnPlus.UseColumnTextForButtonValue = True
                btnPlus.Width = 30
                .Columns.Add(btnPlus)
            End If

            If Not .Columns.Contains("Decrease") Then
                Dim btnMinus As New DataGridViewButtonColumn()
                btnMinus.Name = "Decrease"
                btnMinus.HeaderText = "–"
                btnMinus.Text = "–"
                btnMinus.UseColumnTextForButtonValue = True
                btnMinus.Width = 30
                .Columns.Add(btnMinus)
            End If
        End With
    End Sub

    ' --- Update total label ---
    Private Sub UpdateTotalLabel()
        Dim totalAmount As Decimal = cartTable.AsEnumerable().Sum(Function(row) CDec(row("Total")))
        Label1.Text = "TOTAL: ₱ " & totalAmount.ToString("#,##0.00")
    End Sub

    Private Sub Guna2Button19_Click(sender As Object, e As EventArgs) Handles Guna2Button19.Click

        ' Check if any row is selected in the DataGridView
        If Guna2DataGridView1.SelectedRows.Count > 0 Then
            ' Get the index of the first selected row (assuming SingleRow selection)
            Dim selectedIndex = Guna2DataGridView1.SelectedRows(0).Index

            ' Check if the index is valid and within the bounds of the cartTable
            If selectedIndex >= 0 AndAlso selectedIndex < cartTable.Rows.Count Then
                ' Confirm removal with the user
                Dim result = MessageBox.Show(
                    "Are you sure you want to void the selected item from the cart?",
                    "Confirm Void",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question
                )

                If result = DialogResult.Yes Then
                    ' Remove the corresponding DataRow from the cartTable
                    cartTable.Rows.RemoveAt(selectedIndex)

                    ' Refresh the DataGridView to reflect the change
                    Guna2DataGridView1.Refresh()

                    ' Update the total amount displayed
                    UpdateTotalLabel()

                    MessageBox.Show("Item successfully voided.", "Void Complete", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            Else
                ' Should not happen if check above passes, but good for safety
                MessageBox.Show("Selected row index is invalid.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If
        Else
            MessageBox.Show("Please select an item in the cart to void.", "No Item Selected", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub
    Private Sub DeductInventoryFromTemp(con As SQLiteConnection, trans As SQLiteTransaction)

        ' Loop through each row in the cartTable to deduct inventory
        For Each row As DataRow In cartTable.Rows
            Dim sizeText As String = row("Size").ToString().Trim()      ' unit contains the size
            Dim qtyToDeduct As Integer = Convert.ToInt32(row("Quantity"))

            Dim sqlUpdate As String = "
            UPDATE inventory
            SET qty = qty - @deduct
            WHERE name = @size
            AND qty >= @deduct;
        "

            Using cmdUpdate As New SQLiteCommand(sqlUpdate, con, trans)
                cmdUpdate.Parameters.AddWithValue("@deduct", qtyToDeduct)
                cmdUpdate.Parameters.AddWithValue("@size", sizeText)

                Dim affected As Integer = cmdUpdate.ExecuteNonQuery()

                If affected = 0 Then
                    ' Rollback the main transaction
                    trans.Rollback()
                    Throw New Exception($"Not enough stock or item '{sizeText}' not found in inventory. Transaction cancelled.")
                End If
            End Using
        Next
    End Sub






    Private Sub Guna2Button22_Click(sender As Object, e As EventArgs) Handles Guna2Button22.Click

        If cartTable Is Nothing OrElse cartTable.Rows.Count = 0 Then
            MessageBox.Show("Your cart is empty. Please add items before saving.",
                      "No Items",
                      MessageBoxButtons.OK,
                      MessageBoxIcon.Warning)
            Exit Sub
        End If
        ' --- Get total amount ---
        Dim totalText = Label1.Text.Replace("TOTAL: ₱ ", "").Replace(",", "").Trim()
        Dim totalAmount As Decimal
        If Not Decimal.TryParse(totalText, totalAmount) Then
            MessageBox.Show("Could not read the total amount.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        Dim transactionDate As String = DateTime.Now.ToString("yyyy-MM-dd h:mm tt") ' 2026-02-20 8:05 AM

        Dim paymentMethod = If(Guna2ComboBox1.SelectedItem IsNot Nothing, Guna2ComboBox1.SelectedItem.ToString(), "")
        Dim referenceNumber = Guna2TextBox1.Text.Trim()

        ' --- Validation for GCASH ---
        If paymentMethod = "Gcash" AndAlso String.IsNullOrWhiteSpace(referenceNumber) Then
            MessageBox.Show("Please fill the Reference Number for GCash payment.", "Missing Reference", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        If paymentMethod = "Cash" Then
            ' Clear reference number for Cash payments
            referenceNumber = DBNull.Value.ToString()
        End If

        ' --- Generate next transaction number ---
        LoadNextTransactionNo()
        Dim newTransactionNo As String = Guna2TextBox3.Text   ' formatted 00001, 00002...
        ' --- CASH INPUT (MessageBox-style) ---
        Dim cashGiven As Decimal = 0
        Dim change As Decimal = 0

        If paymentMethod = "Cash" Then
            While True
                Dim input As String = InputBox(
            "TOTAL: ₱ " & totalAmount.ToString("N2") & vbCrLf &
            "Enter cash amount:",
            "Cash Payment"
        )

                ' Cancel = stop transaction
                If String.IsNullOrWhiteSpace(input) Then
                    Exit Sub
                End If

                ' Must be numeric
                If Not Decimal.TryParse(input, cashGiven) Then
                    MessageBox.Show("Please enter a valid amount.", "Invalid Input")
                    Continue While
                End If

                ' No negative
                If cashGiven < 0 Then
                    MessageBox.Show("Cash cannot be negative.", "Invalid Cash")
                    Continue While
                End If

                ' Must be enough
                If cashGiven < totalAmount Then
                    MessageBox.Show("Insufficient cash.", "Payment Error")
                    Continue While
                End If

                change = cashGiven - totalAmount

                MessageBox.Show(
            "CHANGE: ₱ " & change.ToString("N2"),
            "Change",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information
        )
                Exit While
            End While
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()
                Using trans As SQLiteTransaction = con.BeginTransaction()
                    ' ------------------------------------------

                    ' ------------------------------------------
                    Using cmdInvoice As New SQLiteCommand("
                    INSERT INTO invoice (cust_id, transaction_no, date, total, payment_method, reference)
                    VALUES (@cust, @transNo, @date, @total, @method, @ref);", con)
                        cmdInvoice.Transaction = trans
                        cmdInvoice.Parameters.AddWithValue("@cust", newTransactionNo)
                        cmdInvoice.Parameters.AddWithValue("@transNo", newTransactionNo)
                        cmdInvoice.Parameters.AddWithValue("@date", transactionDate)
                        cmdInvoice.Parameters.AddWithValue("@total", totalAmount)
                        cmdInvoice.Parameters.AddWithValue("@method", paymentMethod)
                        cmdInvoice.Parameters.AddWithValue("@ref", If(String.IsNullOrEmpty(referenceNumber), DBNull.Value, referenceNumber))
                        cmdInvoice.ExecuteNonQuery()
                    End Using

                    ' ------------------------------------------
                    ' CREATE TEMP TABLE
                    ' ------------------------------------------
                    Using cmdTemp As New SQLiteCommand("
                    CREATE TEMP TABLE TempSold (
                        sold_id INTEGER PRIMARY KEY AUTOINCREMENT,
                        product_name TEXT,
                        quantity INTEGER,
                        unit TEXT,
                        price REAL,
                        add_on TEXT,
                        add_on_price REAL,
                        total_price REAL,
                        time_and_date TEXT
                    );", con, trans)
                        cmdTemp.ExecuteNonQuery()
                    End Using

                    ' ------------------------------------------
                    ' INSERT CART ITEMS INTO TEMP TABLE
                    ' ------------------------------------------
                    For Each row As DataRow In cartTable.Rows
                        Using cmdInsert As New SQLiteCommand("
                        INSERT INTO TempSold (product_name, quantity, unit, price, add_on, add_on_price, total_price, time_and_date)
                        VALUES (@name, @qty, @unit, @price, @addons, @addonPrice, @total, @date);", con, trans)
                            cmdInsert.Parameters.AddWithValue("@name", row("product_name"))
                            cmdInsert.Parameters.AddWithValue("@qty", row("Quantity"))
                            cmdInsert.Parameters.AddWithValue("@unit", row("Size")) ' or "unit" if that's what you store
                            cmdInsert.Parameters.AddWithValue("@price", row("Price"))
                            cmdInsert.Parameters.AddWithValue("@addons", row("AddOn"))
                            cmdInsert.Parameters.AddWithValue("@addonPrice", row("AddOnPrice"))
                            cmdInsert.Parameters.AddWithValue("@total", row("Total"))
                            cmdInsert.Parameters.AddWithValue("@date", DateTime.Now.ToString("yyyy-MM-dd h:mm tt"))
                            cmdInsert.ExecuteNonQuery()
                        End Using
                    Next

                    ' ------------------------------------------
                    ' PRINT RECEIPT FROM TEMP TABLE
                    ' ------------------------------------------
                    ' ============================
                    ' RECEIPT PRINTING
                    ' ============================

                    Dim printerName As String = "POS-58(copy of 1)"
                    Dim receipt As New StringBuilder()
                    ' ===== VAT COMPUTATION =====


                    Dim transNo As String = Guna2TextBox3.Text
                    Dim peso As String = "P"
                    Dim cashierName As String = Label5.Text


                    ' ===== ESC/POS INIT (MEDYO MALAKI NA FONT) =====
                    receipt.Append(Chr(&H1B) & "@")                 ' Initialize printer
                    receipt.Append(Chr(&H1B) & "t" & Chr(0))        ' UTF-8
                    receipt.Append(Chr(&H1B) & "M" & Chr(0))        ' Font A (MAS MALAKI)
                    receipt.Append(Chr(&H1D) & "!" & Chr(0))        ' Normal width / height
                    ' Normal width / height

                    ' ===== HEADER (CENTER) =====
                    receipt.Append(Chr(&H1B) & "a" & Chr(1))
                    receipt.AppendLine("TAZZAS CAFE")
                    receipt.AppendLine("7 Philippine Gun Club")
                    receipt.AppendLine("Marulas, Valenzuela City")
                    receipt.AppendLine("TIN 355-193-800-00000")
                    receipt.AppendLine("NON VAT REG")
                    receipt.AppendLine("--------------------------------")

                    ' ===== DETAILS (LEFT) =====
                    receipt.Append(Chr(&H1B) & "a" & Chr(0))
                    receipt.AppendLine("Trans No : " & transNo)
                    receipt.AppendLine("Cashier  : " & cashierName)
                    receipt.AppendLine("Date     : " & DateTime.Now.ToString("yyyy-MM-dd hh:mm tt"))
                    receipt.AppendLine("Payment  : " & paymentMethod)
                    receipt.AppendLine("--------------------------------")

                    receipt.AppendLine("--------------------------------")

                    ' ===== ITEMS =====
                    Using cmd As New SQLiteCommand("
SELECT product_name, unit, quantity, price, total_price, add_on, add_on_price 
FROM TempSold;", con, trans)

                        Using r = cmd.ExecuteReader()
                            While r.Read()

                                Dim name As String = r("product_name").ToString()
                                Dim size As String = r("unit").ToString()
                                Dim qty As Integer = CInt(r("quantity"))
                                Dim price As Decimal = CDec(r("price"))
                                Dim total As Decimal = CDec(r("total_price"))
                                Dim addOns As String = r("add_on").ToString()
                                Dim addOnPrice As Decimal = CDec(r("add_on_price"))

                                receipt.AppendLine($"{name} ({size})")

                                If Not String.IsNullOrEmpty(addOns) AndAlso addOns <> "None" Then
                                    receipt.AppendLine("  add-ons: " & addOns & " " & peso & addOnPrice.ToString("N2"))
                                End If

                                receipt.AppendLine($"  {qty} x {peso}{price:N2}    {peso}{total:N2}")
                                receipt.AppendLine()
                            End While
                        End Using
                    End Using



                    ' ===== TOTAL + VAT =====
                    receipt.AppendLine("TOTAL                 : " & peso & " " & totalAmount.ToString("N2"))
                    receipt.AppendLine("--------------------------------")
                    If paymentMethod = "Cash" Then
                        receipt.AppendLine("CASH                  : P " & cashGiven.ToString("N2"))
                        receipt.AppendLine("CHANGE                : P " & change.ToString("N2"))
                        receipt.AppendLine("--------------------------------")
                    End If


                    ' ===== FOOTER =====
                    receipt.Append(Chr(&H1B) & "a" & Chr(1))
                    receipt.AppendLine("THANK YOU FOR YOUR PURCHASE")
                    receipt.AppendLine("THIS SERVES AS YOUR OFFICIAL RECEIPT")
                    receipt.AppendLine()

                    ' ===== FEED + CUT =====
                    receipt.Append(Chr(&H1B) & Chr(&H64) & Chr(1))   ' Feed


                    RawPrinterHelper.SendStringToPrinter(printerName, receipt.ToString())



                    ' ------------------------------------------
                    ' DEDUCT INVENTORY
                    ' ------------------------------------------
                    DeductInventoryFromTemp(con, trans)

                    ' ------------------------------------------
                    ' MOVE TO SOLDPRODUCTS
                    ' ------------------------------------------
                    Using cmdMove As New SQLiteCommand("
INSERT INTO soldproducts 
(product_name, quantity, unit, price, add_on, add_on_price, total_price, time_and_date)
SELECT product_name, quantity, unit, price, add_on, add_on_price, total_price, time_and_date
FROM TempSold;", con, trans)

                        cmdMove.ExecuteNonQuery()
                    End Using


                    ' ------------------------------------------
                    ' DROP TEMP TABLE
                    ' ------------------------------------------
                    Using cmdDropTemp As New SQLiteCommand("DROP TABLE IF EXISTS TempSold;", con, trans)
                        cmdDropTemp.ExecuteNonQuery()
                    End Using


                    ' ------------------------------------------
                    ' COMMIT
                    ' ------------------------------------------
                    trans.Commit()
                End Using
                For Each ctrl As Control In FlowLayoutPanel1.Controls ' Use your actual FlowLayoutPanel
                    For Each innerCtrl As Control In ctrl.Controls
                        If TypeOf innerCtrl Is CheckedListBoxEx Then
                            Dim chk As CheckedListBoxEx = CType(innerCtrl, CheckedListBoxEx)

                            ' Uncheck all items
                            For i As Integer = 0 To chk.Items.Count - 1
                                chk.SetItemChecked(i, False)
                            Next

                            ' Refresh to redraw colors
                            chk.Refresh()
                        End If
                    Next
                Next


                ' ------------------------------------------
                ' UI CLEAN-UP
                ' ------------------------------------------
                MessageBox.Show("Transaction " & newTransactionNo & " saved successfully!", "Success")
                cartTable.Clear()
                Guna2DataGridView1.Refresh()
                UpdateTotalLabel()
                Guna2TextBox1.Clear()


                LoadNextTransactionNo()


            End Using
            If Not Decimal.TryParse(totalText, totalAmount) Then
                MessageBox.Show("Could not read the total amount.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If
        Catch ex As Exception
            MessageBox.Show("Error saving transaction: " & ex.Message, "Database Error")
        End Try
    End Sub






    ' Suppose you have a CheckedListBox named AddOnCheckedList










    Private Sub LoadNextTransactionNo()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim query As String = "
            SELECT IFNULL(MAX(CAST(transaction_no AS INTEGER)), 0) + 1 
            FROM invoice;"

                Using cmd As New SQLiteCommand(query, con)
                    Dim nextCode As Integer = Convert.ToInt32(cmd.ExecuteScalar())

                    ' Format: 00001, 00002, 00003...
                    Guna2TextBox3.Text = nextCode.ToString("D5")
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading next transaction number: " & ex.Message)
        End Try
    End Sub



    Private Sub Guna2Button1_Click(sender As Object, e As EventArgs) Handles Guna2Button1.Click
        If cartTable.Rows.Count = 0 Then
            MessageBox.Show("The cart is already empty.", "Cannot Void", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        ' Confirm removal of ALL items with the user
        Dim result = MessageBox.Show(
            "Are you sure you want to VOID ALL items in the cart?",
            "Confirm Void All",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning
        )

        If result = DialogResult.Yes Then
            ' 🔑 FIX: Clear ALL DataRows from the cartTable
            cartTable.Clear()

            ' Refresh the DataGridView to reflect the change
            Guna2DataGridView1.Refresh()

            ' Update the total amount displayed (should now be ₱ 0.00)
            UpdateTotalLabel()

            MessageBox.Show("All items successfully voided. Cart is empty.", "Void Complete", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
    End Sub

    Private Sub FlowLayoutPanel1_Paint(sender As Object, e As PaintEventArgs) Handles FlowLayoutPanel1.Paint

    End Sub

    Private Sub Guna2TextBox2_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox2.TextChanged
        LoadAllProducts(Guna2TextBox2.Text)
    End Sub

    Private Sub Guna2Button2_Click(sender As Object, e As EventArgs) Handles Guna2Button2.Click
        GroupBox1.Show()
        GroupBox1.BringToFront()
        DASH.Panel9.Visible = False
    End Sub

    Private Sub Guna2Button7_Click(sender As Object, e As EventArgs) Handles Guna2Button7.Click
        GroupBox1.Hide()
        DASH.Panel9.Visible = False
    End Sub

    Private Sub Guna2Button4_Click(sender As Object, e As EventArgs) Handles Guna2Button4.Click
        GroupBox1.Hide()
    End Sub

    Private Sub Guna2Button5_Click(sender As Object, e As EventArgs) Handles Guna2Button5.Click
        ' --- 1. Data Collection and Validation ---

        Dim cID = GenerateNextCancelID()
        Dim cDates = Guna2DateTimePicker2.Value.Date
        Dim cBy = Guna2TextBox9.Text.Trim
        Dim cReason = Guna2TextBox10.Text.Trim
        Dim cCustName = Guna2TextBox4.Text.Trim
        Dim cTotalAmount = Guna2TextBox5.Text.Trim
        Dim cHasCoffee = Guna2TextBox6.Text.Trim
        Dim cHasChickenRice = Guna2TextBox7.Text.Trim
        Dim cItemsDesc = Guna2TextBox8.Text.Trim

        ' Validation: Check if all required fields are filled
        If String.IsNullOrWhiteSpace(cBy) OrElse
   String.IsNullOrWhiteSpace(cReason) OrElse
   String.IsNullOrWhiteSpace(cCustName) OrElse
   String.IsNullOrWhiteSpace(cTotalAmount) OrElse
   String.IsNullOrWhiteSpace(cHasCoffee) OrElse
   String.IsNullOrWhiteSpace(cHasChickenRice) OrElse
   String.IsNullOrWhiteSpace(cItemsDesc) Then

            MessageBox.Show("Please fill out all required fields.", "Missing Information", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        ' Attempt to parse Total Amount to Decimal for safe database storage
        Dim totalAmountDecimal As Decimal
        If Not Decimal.TryParse(cTotalAmount.Replace("₱", "").Replace(",", ""), totalAmountDecimal) Then
            MessageBox.Show("Invalid format for Total Amount.", "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        ' --- 2. Database Insertion using module-level connString ---

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim sql = "
        INSERT INTO canceled_order (
            cancel_id, cancel_date, canceled_by, cancellation_reason, 
            customer_name, total_amount, has_coffee_item, has_chicken_rice_item, 
            items_description
        ) 
        VALUES (
            @id, @date, @by, @reason, 
            @custName, @total, @coffee, @chicken, 
            @desc
        )"

                Using cmd As New SQLiteCommand(sql, con)
                    ' Add parameters
                    cmd.Parameters.AddWithValue("@id", cID)
                    cmd.Parameters.AddWithValue("@date", cDates)
                    cmd.Parameters.AddWithValue("@by", cBy)
                    cmd.Parameters.AddWithValue("@reason", cReason)
                    cmd.Parameters.AddWithValue("@custName", cCustName)
                    cmd.Parameters.AddWithValue("@total", totalAmountDecimal)
                    cmd.Parameters.AddWithValue("@coffee", cHasCoffee)
                    cmd.Parameters.AddWithValue("@chicken", cHasChickenRice)
                    cmd.Parameters.AddWithValue("@desc", cItemsDesc)

                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Canceled Order recorded successfully. ID: " & cID, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

                ' Optional: Clear the input fields after successful save
                Guna2TextBox9.Clear()
                Guna2TextBox10.Clear()
                Guna2TextBox4.Clear()
                Guna2TextBox5.Clear()
                Guna2TextBox6.Clear()
                Guna2TextBox7.Clear()
                Guna2TextBox8.Clear()
                ' Guna2DateTimePicker2.Value = Date.Today
            End Using
        Catch ex As Exception
            MessageBox.Show("Database Error: " & ex.Message, "Error Saving Data", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub

    ' Make sure this function is defined within your form/class.

    Private Function GenerateNextCancelID() As String
        Dim nextCancelID As String = String.Empty

        Try
            Using con As New System.Data.SQLite.SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' SQLite query: get the maximum numeric part of cancel_id and add 1
                Dim query As String = "
                SELECT IFNULL(MAX(CAST(SUBSTR(cancel_id, 2) AS INTEGER)), 0) + 1
                FROM canceled_order;"

                Using cmd As New System.Data.SQLite.SQLiteCommand(query, con)
                    Dim nextCode As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                    ' Format as C0001, C0002, etc.
                    nextCancelID = "C" & nextCode.ToString("D4")
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error generating next Cancel ID: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        Return nextCancelID
    End Function

    Private Sub Label6_Click(sender As Object, e As EventArgs)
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

    Private Sub Guna2DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles Guna2DataGridView1.CellClick
        If e.RowIndex < 0 Then Return ' Header clicked

        Dim row As DataGridViewRow = Guna2DataGridView1.Rows(e.RowIndex)

        If Guna2DataGridView1.Columns(e.ColumnIndex).Name = "Increase" Then
            row.Cells("Quantity").Value = CInt(row.Cells("Quantity").Value) + 1
            UpdateRowTotal(row)
        ElseIf Guna2DataGridView1.Columns(e.ColumnIndex).Name = "Decrease" Then
            If CInt(row.Cells("Quantity").Value) > 1 Then
                row.Cells("Quantity").Value = CInt(row.Cells("Quantity").Value) - 1
                UpdateRowTotal(row)
            End If
        End If
    End Sub
    Private Sub UpdateRowTotal(row As DataGridViewRow)
        Dim price As Decimal = CDec(row.Cells("Price").Value)
        Dim addOnPrice As Decimal = CDec(row.Cells("AddOnPrice").Value)
        Dim qty As Integer = CInt(row.Cells("Quantity").Value)

        ' Add-on increases with the quantity
        row.Cells("Total").Value = (price + addOnPrice) * qty

        UpdateTotalLabel()
    End Sub


    Public Sub panel9()
        DASH.Panel9.Parent = Me
        DASH.Panel9.Location = Guna2TextBox2.Location
        DASH.Panel9.BringToFront()
        DASH.Panel9.Visible = True
    End Sub
    Private Sub Guna2Button3_Click(sender As Object, e As EventArgs) Handles Guna2Button3.Click
        DASH.LoadData()
        panel9()
        GroupBox1.Hide()
    End Sub

    Private Sub Guna2DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles Guna2DataGridView1.CellContentClick

    End Sub

    Private Sub Guna2ContainerControl3_Click(sender As Object, e As EventArgs) Handles Guna2ContainerControl3.Click

    End Sub

    Private Sub CASHIER_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown

        Guna2TextBox20.Focus()
    End Sub

    Private scannedData As String = ""
    Private lastKeystroke As DateTime
    Private Sub CASHIER_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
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
        Dim result As DialogResult = MessageBox.Show("Do you really want to logout?", "Confirm Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            LOGIN.Show()
            Me.Close() ' Correct way to close the app
            LOGIN.Guna2TextBox2.Text = ""
            LOGIN.Guna2TextBox1.Text = ""
        Else
            ' Do nothing (user cancelled)
        End If
    End Sub

    Private Sub Guna2TextBox1_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Guna2TextBox1.KeyPress
        If Not Char.IsDigit(e.KeyChar) AndAlso Not Char.IsControl(e.KeyChar) Then
            e.Handled = True ' Ignore the key press
        End If
    End Sub
End Class

Public Class AddOnItem
    Public Property Name As String
    Public Property Status As String
    Public Property Price As Decimal

    Public Overrides Function ToString() As String
        Return Name.PadRight(20) & " ₱" & Price.ToString("0.00")

    End Function
End Class

Public Class CheckedListBoxEx
    Inherits CheckedListBox

    ' Dictionary to track which items are enabled
    Public EnabledItems As New Dictionary(Of Integer, Boolean)

    Protected Overrides Sub WndProc(ByRef m As Message)
        Const WM_LBUTTONDOWN As Integer = &H201

        If m.Msg = WM_LBUTTONDOWN Then
            ' Get mouse position
            Dim pos As Point = Me.PointToClient(Cursor.Position)
            Dim index As Integer = Me.IndexFromPoint(pos)

            If index >= 0 Then
                Dim enabled As Boolean = True
                If EnabledItems.TryGetValue(index, enabled) AndAlso Not enabled Then
                    ' Block click on disabled item
                    Return
                End If
            End If
        End If

        MyBase.WndProc(m)
    End Sub
End Class
