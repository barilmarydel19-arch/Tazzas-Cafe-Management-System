Imports System.Data.SQLite
Imports System.Drawing
Imports System.Globalization
Imports System.IO


Imports System.Windows.Forms.DataVisualization.Charting
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel
Imports PdfSharp.Pdf
Imports PdfSharp.Drawing
Imports ClosedXML.Excel
Imports Guna.UI2.WinForms
Imports PdfSharp


Public Class DASH



    Public ProductIDToUpdate As Integer = -1
    Private searchDelayTimer As New Timer() With {.Interval = 500}
    Dim backupDone8AM As Boolean = False
    Dim backupDone1PM As Boolean = False



    Private Sub LoadRemovedProducts()
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim query As String = "SELECT * FROM removed_products"

                Using cmd As New SQLiteCommand(query, con)
                    Dim adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)
                    DataGridView4.DataSource = dt
                End Using
            End Using

            ' ✅ Optional: Auto-fit columns and set styles
            With DataGridView4
                ' 🖼️ Image and Row Size
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)

                ' 🖼️ Configure image column if exists
                If .Columns.Contains("img") Then ' use lowercase 'img' from table
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("img"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                    imgCol.Width = 100
                End If

                ' 🎨 Header Style
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(23, 23, 25)
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing

                ' ✨ Row Style
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black


                ' 🧭 General Grid Settings
                .AllowUserToAddRows = False
                .ReadOnly = True
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .RowTemplate.Height = 100
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False

                ' 🧭 Scrollbars & Interaction
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False

            End With

        Catch ex As Exception
            MessageBox.Show("Error loading removed products: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Public Sub LoadData()

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()

                Dim query As String =
                "SELECT sku, name, qty, unit, price, retail_price, date_added, img, categories 
                 FROM inventory"

                ' Create a data adapter to fetch the data
                Using adapter As New SQLiteDataAdapter(query, conn)

                    Dim dataTable As New DataTable()
                    AddActionButtons()

                    adapter.Fill(dataTable)

                    ' Bind the DataTable to the DataGridView
                    DataGridView1.DataSource = dataTable




                    With DataGridView1
                        ' 🖼️ Image and Row Size
                        .RowTemplate.Height = 100
                        .RowHeadersVisible = False
                        .GridColor = Color.FromArgb(210, 210, 230)

                        ' 🖼️ Configure image column if exists
                        If .Columns.Contains("img") Then
                            Dim imgCol As DataGridViewImageColumn =
                            CType(.Columns("img"), DataGridViewImageColumn)
                            imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                            imgCol.Width = 100
                        End If

                        ' 🎨 Header Style
                        .EnableHeadersVisualStyles = False
                        .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                        .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                        .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                        .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                        .ColumnHeadersHeight = 45
                        .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing


                        ' ✨ Row Style
                        .DefaultCellStyle.BackColor = Color.White
                        .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                        .DefaultCellStyle.ForeColor = Color.Black
                        .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                        .DefaultCellStyle.SelectionForeColor = Color.Black


                        ' 🧭 General Grid Settings
                        .AllowUserToAddRows = False
                        .ReadOnly = True
                        .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
                        .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                        .BackgroundColor = Color.White
                        .BorderStyle = BorderStyle.FixedSingle
                        .CellBorderStyle = DataGridViewCellBorderStyle.Single
                        .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                        .AutoGenerateColumns = False

                        ' 🧭 Scrollbars & Interaction
                        .ScrollBars = ScrollBars.Both
                        .MultiSelect = False
                        .AllowUserToResizeRows = False
                        .AllowUserToResizeColumns = False
                    End With

                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try

    End Sub



    Private Sub GroupBox1_Enter(sender As Object, e As EventArgs) Handles GroupBox1.Enter
        ' (You can leave this empty or delete the event handler later)
    End Sub


    Private Sub PictureBox2_Click(sender As Object, e As EventArgs) Handles PictureBox2.Click

    End Sub

    Private Sub Label15_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2Button2_Click(sender As Object, e As EventArgs) Handles Guna2Button2.Click
        Panel8.Show()
        Panel9.Hide()
        Panel5.Hide()
        Panel1.Hide()
        Panel2.Hide()
        CREATEACC.Hide()
        Panel3.Hide()
        Panel4.Hide()

    End Sub

    Private Sub Guna2Button3_Click(sender As Object, e As EventArgs) Handles Guna2Button3.Click
        Panel9.Show()
        Panel8.Hide()
        CREATEACC.Hide()
        Panel5.Hide()
        Panel1.Hide()
        Panel2.Hide()
        Panel3.Hide()
        Panel4.Hide()
    End Sub

    Private Sub Guna2Button1_Click(sender As Object, e As EventArgs) Handles Guna2Button1.Click
        Panel9.Hide()
        LoadInvoiceCount()
        CREATEACC.Hide()
        Panel8.Hide()
        Panel1.Hide()
        Panel2.Hide()
        Panel3.Hide()
        Panel4.Hide()
        Panel5.Hide()
    End Sub





    Private Sub LoadCategories()
        ' Clear existing items
        Guna2ComboBox3.Items.Clear()
        Guna2ComboBox3.Items.Add("") ' Optional empty entry
        Guna2ComboBox3.SelectedIndex = 0

        ' SQL query to get category names
        Dim query As String = "SELECT CategoryName FROM Categories"

        Try
            Using conn As New SQLiteConnection(TAZZAS.connString)
                conn.Open()
                Using cmd As New SQLiteCommand(query, conn)
                    Using reader As SQLiteDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            Guna2ComboBox3.Items.Add(reader("CategoryName").ToString())
                        End While
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading categories: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub LoadProducts()
        Dim query As String = "SELECT * FROM all_Products"

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Using da As New SQLiteDataAdapter(query, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)

                    ' Bind FIRST
                    DataGridView5.DataSource = dt
                End Using
            End Using

            ' Add Edit/Delete buttons AFTER DataSource has been set
            AdActionButtons()

            ' Force Action buttons to ALWAYS be at the end
            If DataGridView5.Columns.Contains("Edit") Then
                DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
            End If

            If DataGridView5.Columns.Contains("Delete") Then
                DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
            End If

            ' ✔ KEEP YOUR OLD DESIGN EXACTLY AS IT IS
            With DataGridView5

                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)

                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn =
                    CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                    imgCol.Width = 100
                End If

                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .EnableHeadersVisualStyles = False

                ' KEEPING YOUR ORIGINAL HEADER DESIGN
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersHeight = 45

                ' KEEPING YOUR ORIGINAL CELL DESIGN
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter

                .AllowUserToAddRows = False
                .AllowUserToResizeRows = False
                .MultiSelect = False
                .ReadOnly = True
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading products: " & ex.Message)
        End Try
    End Sub




    Public Sub CreateInventoryTable()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()


                ' Create inventory table
                '---------------------------------------------
                '---------------------------------------------
                ' Insert inventory sample data
                '---------------------------------------------
                Dim sqlInventory As String =
"CREATE TABLE IF NOT EXISTS inventory (" &
"id INTEGER PRIMARY KEY AUTOINCREMENT, " &
"sku TEXT NOT NULL, " &
"name TEXT NOT NULL, " &
"unit TEXT, " &
"price REAL, " &
"qty INTEGER, " &
"retail_price REAL, " &
"date_added TEXT, " &
"img BLOB, " &
"categories TEXT" &
");"

                Using cmd As New SQLiteCommand(sqlInventory, con)
                    cmd.ExecuteNonQuery()
                End Using






                '---------------------------------------------
                ' Create removed_products table
                '---------------------------------------------
                Dim sqlRemoved As String =
                "CREATE TABLE IF NOT EXISTS removed_products (" &
                "id INTEGER PRIMARY KEY AUTOINCREMENT, " &
                "sku TEXT NOT NULL, " &
                "name TEXT NOT NULL, " &
                "unit TEXT, " &
                "price REAL, " &
                "qty INTEGER, " &
                "retail_price REAL, " &
                "expiration_date TEXT, " &
                "date_added TEXT, " &
                "img BLOB, " &
                "categories TEXT" &
                ");"
                Using cmd As New SQLiteCommand(sqlRemoved, con)
                    cmd.ExecuteNonQuery()
                End Using


                Dim sqlCreateCategoryTable As String =
"CREATE TABLE IF NOT EXISTS productCategory (" &
"CategoryID INTEGER PRIMARY KEY AUTOINCREMENT, " &
"CategoryName TEXT NOT NULL UNIQUE" &
");"

                Using cmdCreateCat As New SQLiteCommand(sqlCreateCategoryTable, con)
                    cmdCreateCat.ExecuteNonQuery()
                End Using



                Console.WriteLine("Categories inserted into the productCategory table.")

                '---------------------------------------------
                ' Create Categories table
                '---------------------------------------------
                Dim sqlCategories As String =
                "CREATE TABLE IF NOT EXISTS Categories (" &
                "CategoryId INTEGER PRIMARY KEY AUTOINCREMENT, " &
                "CategoryName TEXT NOT NULL UNIQUE" &
                ");"
                Using cmd As New SQLiteCommand(sqlCategories, con)
                    cmd.ExecuteNonQuery()
                End Using




                Dim sqlAllProducts As String =
    "CREATE TABLE IF NOT EXISTS all_Products (" &
    "ProductID INTEGER PRIMARY KEY AUTOINCREMENT, " &
    "ProductName TEXT NOT NULL DEFAULT '', " &
    "Size TEXT, " &
    "Category TEXT, " &
    "Price REAL, " &
    "image BLOB" &
    ");"

                Using cmd As New SQLiteCommand(sqlAllProducts, con)
                    cmd.ExecuteNonQuery()
                End Using




                '---------------------------------------------
                ' Create invoice table
                '---------------------------------------------
                Dim sqlInvoice As String =
                "CREATE TABLE IF NOT EXISTS invoice (" &
                "invoice_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
                "cust_id INTEGER, " &
                "date TEXT, " &               ' Use TEXT for dates in SQLite
                "total REAL, " &
                "payment_method TEXT, " &
                "reference TEXT, " &
                "transaction_no TEXT" &
                ");"
                Using cmd As New SQLiteCommand(sqlInvoice, con)
                    cmd.ExecuteNonQuery()
                End Using
                ' Delete all rows from removed_products and reset AUTOINCREMENT



                Dim sql As String = "
            CREATE TABLE IF NOT EXISTS PettyCash (
                ID INTEGER PRIMARY KEY AUTOINCREMENT,
                Amount REAL NOT NULL,
                CashierName TEXT,
                Description TEXT,
                DateAdded DATETIME DEFAULT CURRENT_TIMESTAMP
            )"
                Using cmd As New SQLiteCommand(sql, con)
                    cmd.ExecuteNonQuery()
                End Using





                Dim sqlSoldProducts As String =
"CREATE TABLE IF NOT EXISTS soldproducts (" &
"sold_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
"product_name TEXT, " &
"quantity INTEGER, " &
"unit TEXT, " &
"price REAL, " &
"add_on TEXT, " &
"add_on_price REAL, " &
"total_Price REAL, " &
"time_and_date TEXT" &
");"

                Using cmd As New SQLiteCommand(sqlSoldProducts, con)
                    cmd.ExecuteNonQuery()
                End Using




                Dim sqlCanceledOrder As String =
"CREATE TABLE IF NOT EXISTS canceled_order (" &
"cancel_id TEXT PRIMARY KEY, " &
"cancel_date TEXT, " &
"canceled_by TEXT, " &
"cancellation_reason TEXT, " &
"customer_name TEXT, " &
"total_amount REAL, " &
"has_coffee_item INTEGER, " &
"has_chicken_rice_item INTEGER, " &
"items_description TEXT" &
");"

                Using cmd As New SQLiteCommand(sqlCanceledOrder, con)
                    cmd.ExecuteNonQuery()
                End Using


                Dim sqlAdsOn As String =
"CREATE TABLE IF NOT EXISTS ads_on (" &
"ads_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
"adds_on TEXT NOT NULL, " &
"price REAL, " &
"unit TEXT, " &
"Status TEXT," &
"quantity INTEGER, " &
"expiration_date TEXT" &
");"

                Using cmd As New SQLiteCommand(sqlAdsOn, con)
                    cmd.ExecuteNonQuery()
                End Using




                ' 2. Recreate the table with the new status column

                Dim createTable As String =
"CREATE TABLE IF NOT EXISTS attendance_simple (" &
"attendance_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
"date TEXT NOT NULL, " &
"name TEXT NOT NULL, " &
"time TEXT NOT NULL, " &
"timestamp TEXT NOT NULL CHECK(timestamp IN ('TIME IN','TIME OUT')), " &
"status TEXT NOT NULL CHECK(status IN ('Late','Not Late','Completed'))" &
");"

                Using cmdCreate As New SQLiteCommand(createTable, con)
                    cmdCreate.ExecuteNonQuery()
                End Using


                Dim sqlActivityLogs As String =
        "CREATE TABLE IF NOT EXISTS activity_logs (" &
        "log_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
        "username TEXT NOT NULL, " &         ' Who performed the action
        "action TEXT NOT NULL, " &           ' Action description (e.g., 'Added Product')
        "table_name TEXT, " &                ' Optional: affected table name
        "record_id TEXT, " &                 ' Optional: affected record ID
        "timestamp TEXT NOT NULL DEFAULT (datetime('now','localtime'))" & ' Date and time of action
        ");"

                Using cmd As New SQLiteCommand(sqlActivityLogs, con)
                    cmd.ExecuteNonQuery()
                End Using


            End Using
        Catch ex As Exception
            MessageBox.Show("Error creating tables: " & ex.Message)
        End Try
    End Sub

    Public Sub LoadSoldProducts()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim sql As String = "Select * From soldproducts"

                Using da As New SQLiteDataAdapter(sql, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)

                    DataGridView6.AutoGenerateColumns = True   ' <<< IMPORTANT
                    DataGridView6.DataSource = dt
                End Using
            End Using
            ' Reapply DataGridView styling
            With DataGridView6
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)
                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If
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
                .DefaultCellStyle.SelectionBackColor = Color.LightGray
                .DefaultCellStyle.SelectionForeColor = Color.Black

                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading soldproducts: " & ex.Message)
        End Try
    End Sub




    Public Sub LoadCanceledOrderCount()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim sql As String = "SELECT COUNT(*) FROM canceled_order;"
                Using cmd As New SQLiteCommand(sql, con)
                    Dim count As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                    Label44.Text = count.ToString()     ' Show number in Label44
                End Using

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading cancel count: " & ex.Message)
        End Try
    End Sub


    Public Sub LoadInvoiceCount()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Count all items where qty <= 50
                Dim sql As String = "SELECT COUNT(*) FROM inventory WHERE qty <= 50;"
                Using cmd As New SQLiteCommand(sql, con)
                    Dim countObj As Object = cmd.ExecuteScalar()
                    Dim countLowStock As Integer = 0

                    If countObj IsNot Nothing AndAlso Integer.TryParse(countObj.ToString(), countLowStock) Then
                        Label41.Text = countLowStock.ToString()   ' Show count in Label41
                    Else
                        Label41.Text = "0"
                    End If
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading low stock count: " & ex.Message)
        End Try


    End Sub



    Public Sub LoadNetSales()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Total sold products
                Dim sqlSold As String = "SELECT IFNULL(SUM(total_price), 0) FROM soldproducts;"
                Dim totalSold As Double
                Using cmd As New SQLiteCommand(sqlSold, con)
                    totalSold = Convert.ToDouble(cmd.ExecuteScalar())
                End Using

                ' Total canceled order amount
                Dim sqlCanceled As String = "SELECT IFNULL(SUM(total_amount), 0) FROM canceled_order;"
                Dim totalCanceled As Double
                Using cmd As New SQLiteCommand(sqlCanceled, con)
                    totalCanceled = Convert.ToDouble(cmd.ExecuteScalar())
                End Using

                ' Net sales: sold - canceled
                Dim netSales As Double = totalSold - totalCanceled

                Label9.Text = netSales.ToString("N2")    ' Format money
            End Using

        Catch ex As Exception
            MessageBox.Show("Error calculating net sales: " & ex.Message)
        End Try
    End Sub
    Public Sub LoadTotalCanceledAmount()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim sql As String = "SELECT IFNULL(SUM(total_amount), 0) FROM canceled_order;"
                Using cmd As New SQLiteCommand(sql, con)
                    Dim totalCanceled As Double = Convert.ToDouble(cmd.ExecuteScalar())
                    Label8.Text = totalCanceled.ToString("N2")   ' format as money
                End Using

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading total canceled amount: " & ex.Message)
        End Try
    End Sub




    Public Sub LoadCanceledOrdersToGrid()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim sql As String = "SELECT * FROM canceled_order;"
                Using da As New SQLiteDataAdapter(sql, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    DataGridView7.DataSource = dt
                End Using

            End Using

            With DataGridView7
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)
                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If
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
                .DefaultCellStyle.SelectionBackColor = Color.LightGray
                .DefaultCellStyle.SelectionForeColor = Color.Black

                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading canceled orders: " & ex.Message)
        End Try
    End Sub
    Private Sub LoadCategoriesToComboBox()
        ' 1. Clear any existing items in the ComboBox
        Guna2ComboBox4.Items.Clear()

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' 2. SQL Query to select CategoryName from the productCategory table
                Dim query As String = "SELECT CategoryName FROM productCategory ORDER BY CategoryName"

                Using cmd As New SQLiteCommand(query, con)
                    Using reader As SQLiteDataReader = cmd.ExecuteReader()
                        ' 3. Loop through the results and add each category to the ComboBox
                        While reader.Read()
                            If Not reader.IsDBNull(0) Then
                                Guna2ComboBox4.Items.Add(reader.GetString(0))
                            End If
                        End While
                    End Using
                End Using

            End Using

            ' Optional: Select the first item or set a prompt text
            If Guna2ComboBox4.Items.Count > 0 Then
                Guna2ComboBox4.SelectedIndex = 0
            Else
                Guna2ComboBox4.Text = "-- No Categories Available --"
            End If

        Catch ex As Exception
            MessageBox.Show($"Error loading categories: {ex.Message}", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadAttendance()
        Try
            ' --- 1️⃣ Load attendance data into DataTable ---
            Dim dt As New DataTable()
            Dim sqlSelect As String = "SELECT * FROM attendance_simple;"

            Using con As New SQLiteConnection(connString)
                con.Open()

                ' Create adapter for filling the DataTable
                Using adapter As New SQLiteDataAdapter(sqlSelect, con)
                    adapter.Fill(dt)
                End Using
            End Using

            ' --- 2️⃣ Bind to DataGridView8 ---
            DataGridView8.DataSource = dt

            ' --- 3️⃣ Optional formatting ---
            With DataGridView8
                .RowTemplate.Height = 40
                .RowHeadersVisible = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(23, 23, 25)
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.LightGray
                .DefaultCellStyle.SelectionForeColor = Color.Black
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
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
    Private Sub LoadActivityLogs()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Get the latest 50 records
                Dim sql As String = "SELECT * FROM activity_logs ORDER BY record_id DESC LIMIT 50"

                Dim dt As New DataTable()
                Using da As New SQLiteDataAdapter(sql, con)
                    da.Fill(dt)
                End Using

                ' Bind to DataGridView
                DataGridView9.DataSource = dt

                ' Configure DataGridView appearance
                With DataGridView9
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
                    .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                    .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                End With

                ' Optional: if no records found
                If dt.Rows.Count = 0 Then
                    MessageBox.Show("No activity logs found.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If

            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading activity logs: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Sub loadunits()
        ' Clear existing items first (optional)
        Guna2ComboBox5.Items.Clear()

        ' Add units
        Guna2ComboBox5.Items.Add("pcs")
        Guna2ComboBox5.Items.Add("kg")
        Guna2ComboBox5.Items.Add("g")       ' added grams
        Guna2ComboBox5.Items.Add("ml")
        Guna2ComboBox5.Items.Add("liters")

        ' Optionally set the default selected item
        Guna2ComboBox5.SelectedIndex = 0

    End Sub

    Private Sub LoadPettyCash()
        Try
            Using conn As New SQLiteConnection(TAZZAS.connString)
                conn.Open()

                ' Query to select all petty cash records
                Dim sql As String = "SELECT Id, Amount, Description, CashierName, DateAdded FROM PettyCash ORDER BY DateAdded DESC"

                Using cmd As New SQLiteCommand(sql, conn)
                    Using adapter As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable()
                        adapter.Fill(dt)

                        ' Bind the DataTable to DataGridView10
                        DataGridView10.DataSource = dt

                        ' Optional: adjust column headers
                        DataGridView10.Columns("Id").HeaderText = "ID"
                        DataGridView10.Columns("Amount").HeaderText = "Amount"
                        DataGridView10.Columns("Description").HeaderText = "Description"
                        DataGridView10.Columns("CashierName").HeaderText = "Cashier"
                        DataGridView10.Columns("DateAdded").HeaderText = "Date Added"

                        ' Format Amount as Philippine Peso
                        Dim phCurrency As CultureInfo = CultureInfo.CreateSpecificCulture("en-PH")
                        DataGridView10.Columns("Amount").DefaultCellStyle.Format = "C2"
                        DataGridView10.Columns("Amount").DefaultCellStyle.FormatProvider = phCurrency

                        ' Optional: format DateAdded column
                        DataGridView10.Columns("DateAdded").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"
                    End Using
                End Using
            End Using

            With DataGridView10
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)
                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(23, 23, 25)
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
                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            End With
        Catch ex As Exception
            MessageBox.Show("Error loading petty cash: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub InitializeAttendanceDB()
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()



                Dim createTable As String =
"CREATE TABLE IF NOT EXISTS attendance_simple (" &
"attendance_id INTEGER PRIMARY KEY AUTOINCREMENT, " &
"date TEXT NOT NULL, " &
"name TEXT NOT NULL, " &
"time TEXT NOT NULL, " &
"timestamp TEXT NOT NULL CHECK(timestamp IN ('TIME IN','TIME OUT')), " &
"status TEXT NOT NULL CHECK(status IN ('Late','Not Late','Completed'))" &
");"

                Using cmdCreate As New SQLiteCommand(createTable, con)
                    cmdCreate.ExecuteNonQuery()
                End Using



            End Using

        Catch ex As Exception
            MessageBox.Show("DB Init Error: " & ex.Message,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    '-------------------------------------------
    ' HIDDEN QR TEXTBOX HANDLER
    '-------------------------------------------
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

    '-------------------------------------------
    ' RECORD ATTENDANCE FROM QR
    '-------------------------------------------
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
                    ClearAllTextboxes()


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
                ClearAllTextboxes()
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

            LoadAttendance()



        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message,
                     "Error",
                     MessageBoxButtons.OK,
                     MessageBoxIcon.Error)

        End Try
    End Sub


    Private Sub Dash_Shown(sender As Object, e As EventArgs) Handles Me.Shown
        Guna2TextBox20.Focus() ' initial focus only
    End Sub

    Private Sub ClearAllTextboxes()
        Guna2TextBox1.Clear()
        Guna2TextBox2.Clear()
        Guna2TextBox3.Clear()
        Guna2TextBox4.Clear()
        Guna2TextBox5.Clear()
        Guna2TextBox6.Clear()
        Guna2TextBox7.Clear()
        Guna2TextBox8.Clear()
        Guna2TextBox9.Clear()
        Guna2TextBox10.Clear()
        Guna2TextBox11.Clear()
        Guna2TextBox12.Clear()
        Guna2TextBox13.Clear()
        Guna2TextBox14.Clear()
        Guna2TextBox15.Clear()
        Guna2TextBox16.Clear()
        Guna2TextBox17.Clear()
        Guna2TextBox18.Clear()
        Guna2TextBox19.Clear()
    End Sub
    Public Sub addonsload()
        Using con As New SQLiteConnection(TAZZAS.connString)
            con.Open()
            Dim sqlSelect As String = "SELECT * FROM ads_on"

            Using cmd As New SQLiteCommand(sqlSelect, con)
                Using adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)
                    DataGridView11.DataSource = dt
                End Using
            End Using
        End Using

        With DataGridView11
            ' === LAYOUT & STRUCTURE ===
            .RowTemplate.Height = 40
            .RowHeadersVisible = False
            .ColumnHeadersHeight = 45
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .MultiSelect = False
            .ReadOnly = True
            .AllowUserToAddRows = False
            .AllowUserToResizeRows = False
            .AllowUserToResizeColumns = False
            .AllowUserToOrderColumns = False
            .AutoGenerateColumns = False
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            .ScrollBars = ScrollBars.Both

            ' === BORDERS & APPEARANCE ===
            .BorderStyle = BorderStyle.FixedSingle
            .CellBorderStyle = DataGridViewCellBorderStyle.Single
            .BackgroundColor = Color.White
            .GridColor = Color.FromArgb(210, 210, 230) ' Light gray-blue grid lines

            ' === HEADERS STYLING ===
            .EnableHeadersVisualStyles = False
            .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
            .ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 30, 35) ' Dark header
            .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
            .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5, FontStyle.Bold)
            .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            .ColumnHeadersDefaultCellStyle.Padding = New Padding(5)

            ' === DEFAULT CELL STYLING ===
            .DefaultCellStyle.BackColor = Color.White
            .DefaultCellStyle.ForeColor = Color.FromArgb(50, 50, 50) ' Dark gray text
            .DefaultCellStyle.Font = New Font("Segoe UI", 10.0, FontStyle.Regular)
            .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            .DefaultCellStyle.Padding = New Padding(5)

            ' === SELECTION STYLING ===
            .DefaultCellStyle.SelectionBackColor = Color.FromArgb(230, 240, 255) ' Light blue selection
            .DefaultCellStyle.SelectionForeColor = Color.FromArgb(30, 30, 30)



            ' === IMAGE COLUMN SPECIFIC ===
            If .Columns.Contains("image") Then
                Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                imgCol.DefaultCellStyle.Padding = New Padding(10)
                imgCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            End If

            ' === ROW TEMPLATE ENHANCEMENT ===
            .RowTemplate.DefaultCellStyle.Padding = New Padding(5)
            .RowTemplate.MinimumHeight = 80 ' Minimum height for rows

            ' === CURSOR & INTERACTION ===
            .Cursor = Cursors.Default
        End With

        With DataGridView11
            ' 🖼️ Image and Row Size
            .RowTemplate.Height = 100
            .RowHeadersVisible = False
            .GridColor = Color.FromArgb(210, 210, 230)

            ' 🖼️ Configure image column if exists
            If .Columns.Contains("img") Then
                Dim imgCol As DataGridViewImageColumn =
                            CType(.Columns("img"), DataGridViewImageColumn)
                imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                imgCol.Width = 100
            End If

            ' 🎨 Header Style
            .EnableHeadersVisualStyles = False
            .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
            .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
            .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
            .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
            .ColumnHeadersHeight = 45
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing


            ' ✨ Row Style
            .DefaultCellStyle.BackColor = Color.White
            .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
            .DefaultCellStyle.ForeColor = Color.Black
            .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
            .DefaultCellStyle.SelectionForeColor = Color.Black


            ' 🧭 General Grid Settings
            .AllowUserToAddRows = False
            .ReadOnly = True
            .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
            .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            .BackgroundColor = Color.White
            .BorderStyle = BorderStyle.FixedSingle
            .CellBorderStyle = DataGridViewCellBorderStyle.Single
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .AutoGenerateColumns = False

            ' 🧭 Scrollbars & Interaction
            .ScrollBars = ScrollBars.Both
            .MultiSelect = False
            .AllowUserToResizeRows = False
            .AllowUserToResizeColumns = False
        End With
    End Sub
    Public Sub LOWSTOCKS()
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()
                Dim lowStock As New List(Of String)
                Dim outStock As New List(Of String)
                Using cmd As New SQLiteCommand("SELECT name, qty FROM inventory WHERE qty <= 10;", con)
                    Using reader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim name = reader("name").ToString()
                            Dim qty = Convert.ToInt32(reader("qty"))
                            If qty <= 0 Then
                                outStock.Add(name)
                            Else
                                lowStock.Add($"{name} (Qty: {qty})")
                            End If
                        End While
                    End Using
                End Using

                ' Low Stock Message
                If lowStock.Count > 0 Then
                    Dim msgLow As String = "Low Stock Alert!" & vbCrLf &
                                       $"There are {lowStock.Count} item(s) running low:" & vbCrLf & vbCrLf &
                                       "• " & String.Join(vbCrLf & "• ", lowStock) & vbCrLf & vbCrLf &
                                       "Please restock soon to avoid running out."
                    MessageBox.Show(msgLow, "Low Stock Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End If

                ' Out Of Stock Message
                If outStock.Count > 0 Then
                    Dim msgOut As String = "Out of Stock!" & vbCrLf &
                                       $"There are {outStock.Count} item(s) out of stock:" & vbCrLf & vbCrLf &
                                       "• " & String.Join(vbCrLf & "• ", outStock) & vbCrLf & vbCrLf &
                                       "Please order these immediately!"
                    MessageBox.Show(msgOut, "Out of Stock Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End If
            End Using
        Catch ex As Exception
            MessageBox.Show("Stock check error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub




    Private Sub DASH_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LOWSTOCKS()
        addonsload()
        Me.KeyPreview = True
        ' 1. Initialize DB and tables FIRST
        InitializeAttendanceDB()
        Guna2TextBox20.Focus()

        backup.StartBackupTimer()
        LoadPettyCash()
        loadunits()
        AdActionButtons()
        LoadActivityLogs()
        LoadAttendance()
        LoadCategoriesToComboBox()
        LoadCanceledOrdersToGrid()
        LoadTotalCanceledAmount()
        LoadNetSales()
        LoadInvoiceCount()
        CreateInventoryTable()
        LoadSoldProducts()
        LoadCanceledOrderCount()
        LoadProducts()
        Panel9.Location = Panel8.Location
        LoadData()
        LoadCategories()
        LoadNextProdCode()
        LoadTopSoldProducts()
        LoadTotalSalesChart()
        Loadtodaysales()
        LoadAllTimeSalesToLabel()
        LoadInvoicesToGrid()
        LoadRemovedProducts()
        Guna2ContainerControl6.BorderRadius = 10
        AddHandler searchDelayTimer.Tick, AddressOf searchDelayTimer_Tick

        Guna2ComboBox2.Items.Clear()
        Guna2ComboBox2.Items.AddRange(New Object() {"All", "Today", "Last 7 Days", "Last Month", "Last Year"})
        Guna2ComboBox2.SelectedIndex = 0 ' Default filter
        LoadInvoiceData("All")

        Guna2ComboBox1.Items.Clear()
        Dim filters = {"All", "Today", "Last 7 Days", "Last 1 Month", "Last 1 Year"}
        Guna2ComboBox1.Items.AddRange(filters)
        Guna2ComboBox1.SelectedIndex = 0


        With DataGridView2
            ' === GENERAL SETTINGS ===
            .EnableHeadersVisualStyles = False
            .BackgroundColor = Color.White
            .BorderStyle = BorderStyle.None
            .AllowUserToAddRows = False
            .AllowUserToResizeRows = False
            .RowHeadersVisible = False
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .ReadOnly = True
            .GridColor = Color.Gainsboro
            .ColumnHeadersHeight = 35

            ' === AUTO-FIT ===
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            .Dock = DockStyle.Fill   ' Optional: make it fill the form

            ' === HEADER STYLE ===
            With .ColumnHeadersDefaultCellStyle
                .BackColor = Color.FromArgb(23, 23, 25)
                .ForeColor = Color.White
                .Font = New Font("Segoe UI", 10, FontStyle.Bold)
                .Alignment = DataGridViewContentAlignment.MiddleCenter
            End With

            ' === CELL STYLE ===
            With .DefaultCellStyle
                .BackColor = Color.White
                .ForeColor = Color.Black
                .Font = New Font("Segoe UI", 10, FontStyle.Regular)
                .SelectionBackColor = Color.White
                .SelectionForeColor = Color.Black
                .Padding = New Padding(5, 4, 5, 4)
            End With

            ' === GRID LINE & ROW STYLE ===
            .CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal
            .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
            .RowTemplate.Height = 40
        End With
        Guna2DateTimePicker1.Value = DateTime.Now
        Guna2DateTimePicker2.Value = DateTime.Now
        Guna2DateTimePicker3.Value = DateTime.Now
        Guna2DateTimePicker4.Value = DateTime.Now
        Guna2DateTimePicker5.Value = DateTime.Now
        Guna2DateTimePicker6.Value = DateTime.Now
        Guna2DateTimePicker7.Value = DateTime.Now
        Guna2DateTimePicker8.Value = DateTime.Now



    End Sub

    Public Sub FilterSoldProductsByRange()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Get all rows from soldproducts
                Dim sql As String =
                "SELECT sold_id, product_name, quantity, unit, price, add_on, add_on_price, total_Price, time_and_date FROM soldproducts"

                Dim dt As New DataTable()
                Using da As New SQLiteDataAdapter(sql, con)
                    da.Fill(dt)
                End Using

                ' Determine filter range based on ComboBox selection
                Dim selected As String = If(Guna2ComboBox1.SelectedItem, "All").ToString()
                Dim today As Date = Date.Now
                Dim fromDate As Date
                Dim toDate As Date

                Select Case selected
                    Case "Today"
                        fromDate = today.Date
                        toDate = today.Date.AddDays(1).AddSeconds(-1)
                    Case "Last 7 Days"
                        fromDate = today.AddDays(-7).Date
                        toDate = today.Date.AddDays(1).AddSeconds(-1)
                    Case "Last 1 Month"
                        fromDate = today.AddMonths(-1).Date
                        toDate = today.Date.AddDays(1).AddSeconds(-1)
                    Case "Last 1 Year"
                        fromDate = today.AddYears(-1).Date
                        toDate = today.Date.AddDays(1).AddSeconds(-1)
                    Case "All"
                        fromDate = Date.MinValue
                        toDate = Date.MaxValue
                    Case Else
                        fromDate = Date.MinValue
                        toDate = Date.MaxValue
                End Select

                ' Filter rows based on time_and_date
                Dim filteredRows = dt.AsEnumerable().Where(Function(r)
                                                               Dim strDate As String = r.Field(Of String)("time_and_date")
                                                               Dim dtValue As DateTime

                                                               ' Try parsing "MMM dd yyyy h:mm tt" format
                                                               If DateTime.TryParseExact(strDate, {"MMM dd yyyy h:mmtt", "MMM dd yyyy h:mm tt"},
                                                                                     Globalization.CultureInfo.InvariantCulture,
                                                                                     Globalization.DateTimeStyles.None, dtValue) Then
                                                                   Return dtValue >= fromDate AndAlso dtValue <= toDate
                                                               End If

                                                               Return False
                                                           End Function)

                ' Bind filtered data
                DataGridView6.DataSource = If(filteredRows.Any(), filteredRows.CopyToDataTable(), Nothing)

            End Using
        Catch ex As Exception
            MessageBox.Show("Filter Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub LoadNextProdCode()
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Extract numeric part from sku (after first character) and get max
                Dim query As String = "
                SELECT IFNULL(MAX(CAST(SUBSTR(sku, 2) AS INTEGER)), 0) + 1 
                FROM inventory
            "
                Using cmd As New SQLiteCommand(query, con)
                    Dim nextCode As Integer = Convert.ToInt32(cmd.ExecuteScalar())

                    ' Format as P0001, P0002, etc.
                    Guna2TextBox2.Text = "P" & nextCode.ToString("D4")
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading next product code: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub




    Private Sub FilterInvoicesByDateRange()
        Dim query As String = "SELECT * FROM invoice WHERE date(date) BETWEEN date(@FromDate) AND date(@ToDate)"

        ' Get the selected dates from your Guna2DateTimePickers
        Dim fromDate As Date = Guna2DateTimePicker1.Value.Date
        Dim toDate As Date = Guna2DateTimePicker2.Value.Date

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()
                Using cmd As New SQLiteCommand(query, conn)
                    ' Add parameters as ISO date strings (yyyy-MM-dd)
                    cmd.Parameters.AddWithValue("@FromDate", fromDate.ToString("yyyy-MM-dd"))
                    cmd.Parameters.AddWithValue("@ToDate", toDate.ToString("yyyy-MM-dd"))

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        DataGridView3.DataSource = dt
                    End Using
                End Using
            End Using

            ' Style DataGridView3 for better readability
            With DataGridView3
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)
                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black

                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error filtering invoices: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub SearchCustomer()
        Dim searchText As String = Guna2TextBox6.Text.Trim()
        If String.IsNullOrEmpty(searchText) Then
            LoadInvoiceData() ' Load all if search box is empty
            Return
        End If

        Dim query As String = "
        SELECT * FROM invoice
        WHERE cust_id LIKE @search
           OR transaction_no LIKE @search
           OR date LIKE @search
           OR payment_method LIKE @search
           OR reference LIKE @search
    "

        Using conn As New SQLiteConnection(connString)
            conn.Open()
            Using cmd As New SQLiteCommand(query, conn)
                cmd.Parameters.AddWithValue("@search", "%" & searchText & "%")
                Using adapter As New SQLiteDataAdapter(cmd)
                    Dim table As New DataTable()
                    adapter.Fill(table)
                    DataGridView3.DataSource = table
                End Using
            End Using
        End Using
    End Sub



    Private Sub ExportDataGridViewToExcel()
        Try
            If DataGridView3.Rows.Count = 0 Then
                MessageBox.Show("No data to export.", "Export", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim saveDialog As New SaveFileDialog()
            saveDialog.Filter = "PDF Files (*.pdf)|*.pdf"
            saveDialog.FileName = $"SalesReport_{DateTime.Now:yyyyMMdd_HHmm}.pdf"

            If saveDialog.ShowDialog() <> DialogResult.OK Then Exit Sub

            ' --- Create PDF ---
            Dim pdf As New PdfDocument()
            pdf.Info.Title = "Tazzas Cafe Sales Report"

            Dim page As PdfPage = pdf.AddPage()
            page.Size = PdfSharp.PageSize.A4
            Dim gfx As XGraphics = XGraphics.FromPdfPage(page)

            Dim margin As Double = 40
            Dim yPoint As Double = margin

            ' --- Fonts ---
            Dim titleFont As New XFont("Mistral", 30, XFontStyleEx.Bold)
            Dim headerFont As New XFont("Verdana", 9, XFontStyleEx.Bold)
            Dim dataFont As New XFont("Verdana", 9, XFontStyleEx.Regular)

            ' --- Logo and title centered ---
            Dim logoPath As String = "C:\Users\mary\Downloads\TAZZAS1.0-20251216T090406Z-1-001\TAZZAS1.0\Resources\logo4.png"
            Dim logoWidth As Double = 40
            Dim logoHeight As Double
            Dim titleText As String = "Tazzas Cafe Sales Report"

            If File.Exists(logoPath) Then
                Dim logo As XImage = XImage.FromFile(logoPath)
                logoHeight = (logo.PixelHeight / logo.PixelWidth) * logoWidth

                ' Measure title width
                Dim titleSize As XSize = gfx.MeasureString(titleText, titleFont)

                ' Total width of logo + gap + title
                Dim gap As Double = 10
                Dim totalWidth As Double = logoWidth + gap + titleSize.Width

                ' Calculate starting X for centering
                Dim startX As Double = (page.Width.Point - totalWidth) / 2
                Dim startY As Double = yPoint

                ' Draw logo
                gfx.DrawImage(logo, startX, startY, logoWidth, logoHeight)

                ' Draw title vertically centered with logo
                Dim titleY As Double = startY + (logoHeight / 2) - (titleFont.Height / 2)
                gfx.DrawString(titleText, titleFont, XBrushes.Black, New XRect(startX + logoWidth + gap, titleY, titleSize.Width, titleFont.Height), XStringFormats.TopLeft)

                ' Move yPoint below tallest element
                yPoint += Math.Max(logoHeight, titleFont.Height) + 10
            Else
                MessageBox.Show("Logo file not found: " & logoPath)
                gfx.DrawString(titleText, titleFont, XBrushes.Black, New XRect(0, yPoint, page.Width, 40), XStringFormats.TopCenter)
                yPoint += 40
            End If

            ' --- Date ---
            gfx.DrawString($"Report Generated: {DateTime.Now:dd/MM/yyyy HH:mm}", dataFont, XBrushes.Black, New XRect(margin, yPoint, page.Width - 2 * margin, 20), XStringFormats.TopRight)
            yPoint += 30

            ' --- Calculate dynamic column widths ---
            Dim colCount As Integer = DataGridView3.Columns.Count
            Dim colWidths(colCount - 1) As Double

            For i As Integer = 0 To colCount - 1
                Dim maxWidth As Double = gfx.MeasureString(DataGridView3.Columns(i).HeaderText, headerFont).Width + 10
                For Each row As DataGridViewRow In DataGridView3.Rows
                    If Not row.IsNewRow Then
                        Dim cellText As String = If(row.Cells(i).Value?.ToString(), "")
                        Dim textWidth As Double = gfx.MeasureString(cellText, dataFont).Width + 10
                        If textWidth > maxWidth Then maxWidth = textWidth
                    End If
                Next
                colWidths(i) = maxWidth
            Next

            Dim totalTableWidth As Double = colWidths.Sum()
            Dim scaleFactor As Double = (page.Width - 2 * margin) / totalTableWidth
            For i As Integer = 0 To colCount - 1
                colWidths(i) *= scaleFactor
            Next

            ' --- Draw table headers ---
            Dim rowHeight As Double = 25
            Dim colX As Double = margin
            For i As Integer = 0 To colCount - 1
                gfx.DrawRectangle(XPens.Gray, XBrushes.Black, colX, yPoint, colWidths(i), rowHeight)
                gfx.DrawString(DataGridView3.Columns(i).HeaderText, headerFont, XBrushes.White, New XRect(colX, yPoint, colWidths(i), rowHeight), XStringFormats.Center)

                colX += colWidths(i)
            Next
            yPoint += rowHeight

            ' --- Draw table data ---
            For Each row As DataGridViewRow In DataGridView3.Rows
                If Not row.IsNewRow Then
                    colX = margin
                    Dim maxRowHeight As Double = rowHeight
                    ' Calculate max height for this row
                    For i As Integer = 0 To colCount - 1
                        Dim cellText As String = If(row.Cells(i).Value?.ToString(), "")
                        Dim textSize As XSize = gfx.MeasureString(cellText, dataFont)
                        Dim lines As Integer = Math.Ceiling(textSize.Width / colWidths(i))
                        Dim cellHeight As Double = lines * dataFont.Height + 6
                        If cellHeight > maxRowHeight Then maxRowHeight = cellHeight
                    Next

                    ' Draw each cell
                    For i As Integer = 0 To colCount - 1
                        Dim cellText As String = If(row.Cells(i).Value?.ToString(), "")
                        gfx.DrawRectangle(XPens.Gray, colX, yPoint, colWidths(i), maxRowHeight)
                        gfx.DrawString(cellText, dataFont, XBrushes.Black, New XRect(colX, yPoint, colWidths(i), maxRowHeight), XStringFormats.Center)

                        colX += colWidths(i)
                    Next
                    yPoint += maxRowHeight

                    ' --- Page break ---
                    If yPoint + 40 > page.Height.Point Then
                        page = pdf.AddPage()
                        page.Size = PdfSharp.PageSize.A4
                        gfx = XGraphics.FromPdfPage(page)
                        yPoint = margin
                    End If
                End If
            Next

            ' --- Footer ---
            yPoint += 20
            gfx.DrawString("End of Report", dataFont, XBrushes.Black, New XRect(0, yPoint, page.Width, 20), XStringFormats.TopCenter)

            ' --- Save PDF ---
            pdf.Save(saveDialog.FileName)
            MessageBox.Show("PDF exported successfully!", "Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information)

        Catch ex As Exception
            MessageBox.Show("Error exporting PDF: " & ex.Message, "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub






    ' 🔹 Load Data based on ComboBox filter
    Private Sub LoadInvoiceData(Optional filterType As String = "All")
        ' Base query
        Dim query As String = "SELECT * FROM invoice"

        ' Apply date filter
        Select Case filterType
            Case "Today"
                query &= " WHERE datetime(date) >= datetime('now','localtime','start of day') " &
                     "AND datetime(date) <= datetime('now','localtime','start of day','+1 day','-1 second')"
            Case "Last 7 Days"
                query &= " WHERE datetime(date) >= datetime('now','localtime','-7 days')"
            Case "Last Month"
                query &= " WHERE datetime(date) >= datetime('now','localtime','-1 month')"
            Case "Last Year"
                query &= " WHERE datetime(date) >= datetime('now','localtime','-1 year')"
            Case Else
                ' All — no filter
        End Select

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()
                Using cmd As New SQLiteCommand(query, conn)
                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        DataGridView3.DataSource = dt
                    End Using
                End Using
            End Using

            ' ------------------ DataGridView Styling ------------------
            With DataGridView3
                .RowTemplate.Height = 100
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)
                If .Columns.Contains("image") Then
                    Dim imgCol As DataGridViewImageColumn = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If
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
                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading invoices: " & ex.Message & vbCrLf & vbCrLf & "Query: " & query,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub





    Private Sub LoadInvoicesToGrid()
        Dim query As String = "SELECT * FROM invoice"

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()

                Using cmd As New SQLiteCommand(query, conn)
                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)

                        ' Bind to your DataGridView
                        DataGridView3.DataSource = dt
                    End Using
                End Using
            End Using

            ' Optional: Auto-fit columns and set styles
            With DataGridView3
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .ReadOnly = True
                .AllowUserToAddRows = False
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .DefaultCellStyle.Font = New Font("Segoe UI", 10)
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 11, FontStyle.Bold)

            End With

        Catch ex As Exception
            MessageBox.Show("Error loading invoices: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub LoadAllTimeSalesToLabel()
        Dim totalSales As Decimal = 0D

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()

                ' ✅ Query: sum of ALL totals (no date filter)
                Dim query As String = "SELECT SUM(total) FROM invoice"

                Using cmd As New SQLiteCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                        totalSales = Convert.ToDecimal(result)
                    End If
                End Using
            End Using
        Catch ex As Exception
            totalSales = 0D
        End Try

        ' ✅ Display formatted value in Label9 (₱1,234.56)
        Label9.Text = "₱" & totalSales.ToString("N2")
    End Sub


    Private Sub Loadtodaysales()
        Dim todaySales As Decimal = 0D

        Try
            Using conn As New SQLiteConnection(connString)
                conn.Open()

                ' ✅ Query: total sales for today only
                Dim query As String = "SELECT SUM(total) FROM invoice WHERE date(date) = date('now', 'localtime')"

                Using cmd As New SQLiteCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                        todaySales = Convert.ToDecimal(result)
                    End If
                End Using
            End Using
        Catch ex As Exception
            ' Optional: log the error
            Console.WriteLine("Error loading today's sales: " & ex.Message)
            todaySales = 0D
        End Try

        ' ✅ Display formatted amount in Label10
        Label10.Text = "₱" & todaySales.ToString("N2")
    End Sub




    Private Sub LoadTotalSalesChart()
        ' --- Create Chart ---
        Dim barChart As New Chart()
        barChart.BackColor = Color.White
        barChart.BorderlineWidth = 2
        barChart.Dock = DockStyle.Fill
        barChart.Margin = New Padding(0)

        ' --- Chart Area ---
        Dim chartArea As New ChartArea("BarArea")
        chartArea.BackColor = Color.Transparent
        chartArea.Position = New ElementPosition(5, 5, 90, 90)
        chartArea.InnerPlotPosition = New ElementPosition(10, 10, 80, 80)
        chartArea.AxisX.MajorGrid.LineColor = Color.LightGray
        chartArea.AxisY.MajorGrid.LineColor = Color.LightGray
        chartArea.AxisX.LabelStyle.Font = New Font("Segoe UI", 10, FontStyle.Regular)
        chartArea.AxisY.LabelStyle.Font = New Font("Segoe UI", 10, FontStyle.Regular)
        barChart.ChartAreas.Add(chartArea)

        ' --- Series (Bar) ---
        Dim series As New Series("TotalSales")
        series.ChartType = SeriesChartType.Column
        series.IsValueShownAsLabel = True
        series.Font = New Font("Segoe UI", 11, FontStyle.Bold)
        series.LabelForeColor = Color.FromArgb(23, 23, 25)
        series.Color = Color.FromArgb(23, 23, 25)
        barChart.Series.Add(series)

        ' --- Read total from SQLite DB ---
        Dim totalSales As Decimal = 0D


        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()
                Dim query As String = "SELECT IFNULL(SUM(total),0) FROM invoice"
                Using cmd As New SQLiteCommand(query, con)
                    Dim result = cmd.ExecuteScalar()
                    If result IsNot Nothing Then
                        totalSales = Convert.ToDecimal(result)
                    End If
                End Using
            End Using
        Catch ex As Exception
            totalSales = 0D
            MessageBox.Show("Error loading total sales from SQLite: " & ex.Message)
        End Try

        ' --- Add data point ---
        Dim idx As Integer = series.Points.AddY(totalSales)
        series.Points(idx).AxisLabel = "Total Sales"
        series.Points(idx).LegendText = "Total Sales"

        ' --- Title ---
        Dim titleTop As New Title("Total Sales", Docking.Top, New Font("Segoe UI", 12, FontStyle.Bold), Color.Black)
        barChart.Titles.Add(titleTop)

        ' --- Rounded Panel ---
        Dim roundedPanel As New Guna.UI2.WinForms.Guna2Panel()
        roundedPanel.Size = New Size(400, 300)
        roundedPanel.FillColor = Color.White
        roundedPanel.BorderColor = Color.White
        roundedPanel.BorderThickness = 1
        roundedPanel.BorderRadius = 10
        roundedPanel.Padding = New Padding(10)
        roundedPanel.ShadowDecoration.Enabled = False

        ' --- Add chart inside panel ---
        roundedPanel.Controls.Add(barChart)

        ' --- Add to container ---
        Guna2ContainerControl5.Controls.Clear()
        Guna2ContainerControl5.Controls.Add(roundedPanel)
        roundedPanel.Dock = DockStyle.Fill
    End Sub

    Public Sub LoadTopSoldProducts()
        Dim query As String = "
        SELECT product_name, COUNT(*) AS name_count
        FROM soldproducts
        GROUP BY product_name
        ORDER BY name_count DESC
        LIMIT 5
    "

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                Using adapter As New SQLiteDataAdapter(query, con)
                    Dim table As New DataTable()
                    adapter.Fill(table)
                    DataGridView2.DataSource = table
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading top sold products: " & ex.Message)
        End Try
    End Sub




    Private Sub Guna2Button7_Click(sender As Object, e As EventArgs) Handles Guna2Button7.Click
        Panel8.Visible = True
    End Sub

    Private Sub Panel8_Paint(sender As Object, e As PaintEventArgs) Handles Panel8.Paint

    End Sub

    Private Sub Guna2ComboBox2_SelectedIndexChanged(sender As Object, e As EventArgs) Handles Guna2ComboBox2.SelectedIndexChanged, Guna2TextBox6.MouseEnter
        Dim selectedFilter = Guna2ComboBox2.SelectedItem.ToString
        LoadInvoiceData(selectedFilter)
    End Sub

    Private Sub Guna2Button8_Click(sender As Object, e As EventArgs) Handles Guna2Button8.Click
        ExportDataGridViewToExcel()
    End Sub

    Private Sub Guna2Button9_Click(sender As Object, e As EventArgs) Handles Guna2Button9.Click
        FilterInvoicesByDateRange()
    End Sub

    Private Sub PictureBox3_Click(sender As Object, e As EventArgs)
        SearchCustomer()

    End Sub

    Private Sub PictureBox4_Click(sender As Object, e As EventArgs) Handles PictureBox4.Click
        LoadInvoicesToGrid()
    End Sub

    Private Sub Guna2TextBox6_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox6.TextChanged
        searchDelayTimer.Stop()
        searchDelayTimer.Start()
    End Sub

    Private Sub searchDelayTimer_Tick(sender As Object, e As EventArgs)
        searchDelayTimer.Stop()
        SearchCustomer()
    End Sub

    Private Sub Guna2Button11_Click(sender As Object, e As EventArgs) Handles Guna2Button11.Click
        Try
            ' Create a file dialog to choose an image
            Using openFileDialog As New OpenFileDialog
                openFileDialog.Title = "Select Product Image"
                openFileDialog.Filter = "Image Files|*.jpg;*.jpeg;*.png;*.bmp;*.gif"

                ' If the user selects an image and clicks OK
                If openFileDialog.ShowDialog = DialogResult.OK Then
                    ' Display the image in PictureBox3
                    PictureBox3.Image = Image.FromFile(openFileDialog.FileName)

                    ' Adjust image layout (optional)
                    PictureBox3.SizeMode = PictureBoxSizeMode.Zoom
                End If
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading image: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub Guna2Button13_Click(sender As Object, e As EventArgs) Handles Guna2Button13.Click
        ' Validate required fields
        If String.IsNullOrWhiteSpace(Guna2TextBox2.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox3.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox3.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox4.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox5.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox7.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox5.Text) OrElse
       PictureBox3.Image Is Nothing Then

            MessageBox.Show("Please fill out all fields, select an image, and choose valid dates before saving.",
                    "Missing Information", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Check for duplicate product
        If productexists(Guna2TextBox3.Text) Then
            MessageBox.Show("Product name already exists!", "Duplicate", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Validate numeric inputs
        Dim qty, price, retail As Decimal
        If Not Decimal.TryParse(Guna2TextBox7.Text, qty) OrElse
       Not Decimal.TryParse(Guna2TextBox4.Text, price) OrElse
       Not Decimal.TryParse(Guna2TextBox5.Text, retail) Then
            MessageBox.Show("Please enter valid numbers for quantity and prices.", "Invalid Input", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If price <= retail Then
            MessageBox.Show("Price must be higher than the Retail price.", "Invalid Price", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            ' Convert image to bytes
            Dim imgbytes() As Byte
            Using ms As New MemoryStream
                PictureBox3.Image.Save(ms, PictureBox3.Image.RawFormat)
                imgbytes = ms.ToArray
            End Using

            If Guna2DateTimePicker4.Value <= Guna2DateTimePicker3.Value Then
                MessageBox.Show("Expiration date cannot be earlier than or equal to date added.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub  ' Or Return, depending on your method
            End If

            ' Insert into SQLite database
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim query = "INSERT INTO inventory 
        (sku, name, qty, price, retail_price, img, date_added, unit, categories, expiration_date) 
        VALUES (@sku, @name, @qty, @price, @retail_price, @img, @date_added, @unit, @categories, @expiration_date)"

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@sku", Guna2TextBox2.Text)
                    cmd.Parameters.AddWithValue("@name", Guna2TextBox3.Text)
                    cmd.Parameters.AddWithValue("@qty", qty)
                    cmd.Parameters.AddWithValue("@price", price)
                    cmd.Parameters.AddWithValue("@retail_price", retail)
                    cmd.Parameters.AddWithValue("@img", imgbytes)
                    cmd.Parameters.AddWithValue("@unit", Guna2ComboBox5.Text)
                    cmd.Parameters.AddWithValue("@date_added", Guna2DateTimePicker3.Value.ToString("yyyy-MM-dd"))
                    cmd.Parameters.AddWithValue("@categories", Guna2ComboBox3.Text)
                    cmd.Parameters.AddWithValue("@expiration_date", Guna2DateTimePicker4.Value.ToString("yyyy-MM-dd"))  ' Added expiration_date parameter

                    cmd.ExecuteNonQuery()

                    ' Log the activity using username from Label1 and product name from Guna2TextBox3
                    LogAdd(Label1.Text, "inventory", "Added Product: " & Guna2TextBox3.Text)
                    loadunits()
                    LoadData()
                End Using
            End Using

            MessageBox.Show("Product added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            clearfields()
            LoadCategories()
            LoadNextProdCode()

        Catch ex As Exception
            MessageBox.Show("Error adding product: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Function productexists(productname As String) As Boolean
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()
                Using cmd As New SQLiteCommand("SELECT COUNT(*) FROM inventory WHERE name = @name", con)
                    cmd.Parameters.AddWithValue("@name", productname)
                    Dim count As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                    Return count > 0
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error checking product name: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return False
        End Try
    End Function




    Private Sub clearfields()
        Guna2TextBox2.Clear()
        Guna2TextBox3.Clear()
        Guna2TextBox4.Clear()
        Guna2TextBox5.Clear()
        Guna2TextBox7.Clear()

        ' REMOVE or COMMENT OUT these two lines:
        ' Guna2ComboBox5.Items.Clear()
        ' Guna2ComboBox3.Items.Clear()

        ' Just reset the selection instead:
        Guna2ComboBox5.SelectedIndex = -1
        Guna2ComboBox5.Text = ""

        Guna2ComboBox3.SelectedIndex = -1
        Guna2ComboBox3.Text = ""

        PictureBox3.Image = Nothing
    End Sub

    Private Sub Guna2Button12_Click(sender As Object, e As EventArgs) Handles Guna2Button12.Click
        Guna2ContainerControl7.Visible = False
        LoadData()
        clearfields()
        Guna2Button15.Enabled = True

        Guna2Button13.Enabled = True
        Guna2Button10.Enabled = True


    End Sub

    Private Sub Guna2Button10_Click(sender As Object, e As EventArgs) Handles Guna2Button10.Click
        LoadNextProdCode()
        Guna2TextBox1.Text = ""
        Guna2ContainerControl7.Visible = True
        Guna2Button13.Enabled = True
        Guna2Button15.Enabled = False


    End Sub

    Private Sub LoadProductDetails(skuOrName As String)
        Guna2Button13.Enabled = False

        If String.IsNullOrWhiteSpace(skuOrName) Then
            MessageBox.Show("Please enter a product name or SKU to search.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Guna2ContainerControl7.Visible = False
            Exit Sub
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim query As String = "SELECT * FROM inventory WHERE sku = @search OR name = @search"
                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@search", skuOrName)

                    Dim dt As New DataTable()
                    Using adapter As New SQLiteDataAdapter(cmd)
                        adapter.Fill(dt)
                    End Using

                    If dt.Rows.Count > 0 Then
                        Dim row = dt.Rows(0)

                        ' 🧾 Fill fields
                        Guna2TextBox2.Text = row("sku").ToString()
                        Guna2TextBox3.Text = row("name").ToString()
                        Guna2TextBox7.Text = row("qty").ToString()
                        Guna2TextBox4.Text = row("price").ToString()
                        Guna2TextBox5.Text = row("retail_price").ToString()
                        Guna2ComboBox5.Text = row("unit").ToString()

                        ' 🕓 Handle date fields
                        If Not IsDBNull(row("date_added")) Then
                            Guna2DateTimePicker3.Value = Convert.ToDateTime(row("date_added"))
                        End If

                        ' 🏷️ Handle category
                        If Not IsDBNull(row("categories")) Then
                            Guna2ComboBox3.Text = row("categories").ToString()
                        End If

                        ' 🖼 Load product image
                        If Not IsDBNull(row("img")) Then
                            Dim arrImage = CType(row("img"), Byte())
                            Using mstream As New MemoryStream(arrImage)
                                PictureBox3.Image = Image.FromStream(mstream)
                            End Using
                        Else
                            PictureBox3.Image = Nothing
                        End If

                        ' ✅ Show edit container
                        Guna2ContainerControl7.Visible = True
                    Else
                        MessageBox.Show("No product record found.", "Inventory", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Guna2ContainerControl7.Visible = False
                        clearfields()
                    End If
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error connecting to database: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub Guna2Button15_Click(sender As Object, e As EventArgs) Handles Guna2Button15.Click
        ' 🔸 Validate required fields
        If String.IsNullOrWhiteSpace(Guna2TextBox2.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox3.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox4.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox5.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox7.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox5.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox3.Text) OrElse
       Guna2DateTimePicker3.Value = Date.MinValue Then

            MessageBox.Show("Please fill out all fields and choose a valid date before saving.",
                        "Missing Information", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 🔹 Validate numeric fields
        Dim qty, price, retail As Decimal
        If Not Decimal.TryParse(Guna2TextBox7.Text, qty) OrElse
       Not Decimal.TryParse(Guna2TextBox4.Text, price) OrElse
       Not Decimal.TryParse(Guna2TextBox5.Text, retail) Then
            MessageBox.Show("Please enter valid numbers for quantity and prices.", "Invalid Input", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If


        ' ⚠️ Ensure retail price < product price
        If retail >= price Then
            MessageBox.Show("Retail price must be less than the product price.", "Invalid Price", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            ' 🖼 Safely convert image to byte array
            Dim imgData As Byte() = Nothing
            If PictureBox3.Image IsNot Nothing Then
                Using cloneImg As New Bitmap(PictureBox3.Image)
                    Using ms As New MemoryStream
                        cloneImg.Save(ms, Imaging.ImageFormat.Png)
                        imgData = ms.ToArray
                    End Using
                End Using
            End If

            ' ✅ SQLite Update Query
            Dim query = "
        UPDATE inventory
        SET 
            name = @name,
            qty = @qty,
            price = @price,
            retail_price = @retail_price,
            img = @img,
            date_added = @added,
            unit = @unit,
            categories = @categories
        WHERE sku = @sku
        "

            Using con As New SQLiteConnection(connString)
                con.Open()

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@sku", Guna2TextBox2.Text)
                    cmd.Parameters.AddWithValue("@name", Guna2TextBox3.Text)
                    cmd.Parameters.AddWithValue("@qty", qty)
                    cmd.Parameters.AddWithValue("@price", price)
                    cmd.Parameters.AddWithValue("@retail_price", retail)
                    cmd.Parameters.AddWithValue("@added", Guna2DateTimePicker3.Value)
                    cmd.Parameters.AddWithValue("@unit", Guna2ComboBox5.Text)
                    cmd.Parameters.AddWithValue("@categories", Guna2ComboBox3.Text)
                    Logupdate(Label1.Text, "inventory", "Updated a record: " & Guna2TextBox3.Text)
                    loadunits()

                    If imgData IsNot Nothing Then
                        cmd.Parameters.Add("@img", DbType.Binary).Value = imgData
                    Else
                        cmd.Parameters.Add("@img", DbType.Binary).Value = DBNull.Value
                    End If

                    Dim rowsAffected = cmd.ExecuteNonQuery

                    If rowsAffected > 0 Then
                        MessageBox.Show("Product updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                        LoadData()
                        clearfields()

                        loadunits()
                        LoadNextProdCode()
                        LoadCategories()
                    Else
                        MessageBox.Show("No record found with the given product code.", "Update Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    End If
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error updating product: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub







    Private Sub Guna2TextBox1_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox1.TextChanged
        Dim searchText As String = Guna2TextBox1.Text.Trim()

        ' 🟡 If search bar is empty, reload all data
        If String.IsNullOrWhiteSpace(searchText) Then
            LoadData()
            Exit Sub
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' 🔍 Updated query for your columns (sku, name, etc.)
                Dim query As String = "
            SELECT 
                sku,
                name,
                qty,
                price,
                retail_price,
                unit,
                categories,
                date_added,
                expiration_date,
                img
            FROM inventory
            WHERE sku LIKE @search OR name LIKE @search OR categories LIKE @search
            "

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@search", "%" & searchText & "%")

                    Dim adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)

                    ' 🖥 Display results in DataGridView
                    DataGridView1.DataSource = dt
                End Using
            End Using



        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub Guna2Button4_Click(sender As Object, e As EventArgs) Handles Guna2Button4.Click
        Panel1.Visible = True
        LoadRemovedProducts()
        Panel2.Hide()
        Panel5.Hide()
        CREATEACC.Hide()
        Panel9.Hide()
        Panel8.Hide()
        Panel3.Hide()
    End Sub

    Private Sub Guna2Button23_Click(sender As Object, e As EventArgs) Handles Guna2Button23.Click
        If String.IsNullOrWhiteSpace(Guna2TextBox13.Text) Then
            MessageBox.Show("Please enter a product code or product name to restore.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' ✅ Confirm restore action
        Dim confirm = MessageBox.Show(
        "Are you sure you want to restore this product back to the inventory?",
        "Confirm Restore",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question
    )

        If confirm = DialogResult.No Then Exit Sub

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                ' Step 1️⃣: Check if product exists in removed_products
                Dim selectQuery As String = "
                SELECT * FROM removed_products 
                WHERE sku = @search OR name = @search
            "
                Using cmdSelect As New SQLiteCommand(selectQuery, con)
                    cmdSelect.Parameters.AddWithValue("@search", Guna2TextBox13.Text)

                    Dim adapter As New SQLiteDataAdapter(cmdSelect)
                    Dim dt As New DataTable
                    adapter.Fill(dt)

                    If dt.Rows.Count = 0 Then
                        MessageBox.Show("No matching record found in removed products.", "Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Exit Sub
                    End If

                    Dim row = dt.Rows(0)

                    ' Step 2️⃣: Prevent duplicate restore (if already in inventory)
                    Dim checkExistQuery As String = "SELECT COUNT(*) FROM inventory WHERE sku = @sku"
                    Using cmdCheck As New SQLiteCommand(checkExistQuery, con)
                        cmdCheck.Parameters.AddWithValue("@sku", row("sku"))
                        Dim exists As Integer = Convert.ToInt32(cmdCheck.ExecuteScalar())
                        If exists > 0 Then
                            MessageBox.Show("A product with this code already exists in the inventory.", "Duplicate Product", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Exit Sub
                        End If
                    End Using

                    ' Step 3️⃣: Insert back to inventory
                    Dim insertQuery As String = "
                    INSERT INTO inventory 
                    (sku, name, qty, price, retail_price, img, date_added, categories, expiration_date, unit)
                    VALUES 
                    (@sku, @name, @qty, @price, @retail_price, @img, @added, @categories, @expiration_date, @unit)
                "
                    Using cmdInsert As New SQLiteCommand(insertQuery, con)
                        cmdInsert.Parameters.AddWithValue("@sku", row("sku"))
                        cmdInsert.Parameters.AddWithValue("@name", row("name"))
                        cmdInsert.Parameters.AddWithValue("@qty", row("qty"))
                        cmdInsert.Parameters.AddWithValue("@price", row("price"))
                        cmdInsert.Parameters.AddWithValue("@retail_price", row("retail_price"))
                        cmdInsert.Parameters.AddWithValue("@added", If(IsDBNull(row("date_added")), DBNull.Value, row("date_added")))
                        cmdInsert.Parameters.AddWithValue("@categories", If(IsDBNull(row("categories")), DBNull.Value, row("categories")))
                        cmdInsert.Parameters.AddWithValue("@expiration_date", If(IsDBNull(row("expiration_date")), DBNull.Value, row("expiration_date")))
                        cmdInsert.Parameters.AddWithValue("@unit", If(IsDBNull(row("unit")), DBNull.Value, row("unit")))

                        If Not IsDBNull(row("img")) Then
                            cmdInsert.Parameters.AddWithValue("@img", row("img"))
                        Else
                            cmdInsert.Parameters.AddWithValue("@img", DBNull.Value)
                        End If

                        cmdInsert.ExecuteNonQuery()
                    End Using

                    ' Step 4️⃣: Delete record from removed_products
                    Dim deleteQuery As String = "
                    DELETE FROM removed_products 
                    WHERE sku = @search OR name = @search
                "
                    Using cmdDelete As New SQLiteCommand(deleteQuery, con)
                        cmdDelete.Parameters.AddWithValue("@search", Guna2TextBox13.Text)
                        cmdDelete.ExecuteNonQuery()
                    End Using

                    ' Step 5️⃣: Cleanup and feedback
                    MessageBox.Show("✅ Product restored successfully to inventory!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    clearfields()
                    LoadData()
                    Guna2TextBox13.Clear()
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error while restoring product: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub Guna2TextBox13_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox13.TextChanged
        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim query As String

                ' 🔍 Show all if search bar is empty, otherwise filter by SKU or name
                If String.IsNullOrWhiteSpace(Guna2TextBox13.Text) Then
                    query = "SELECT sku, name, qty, unit, price, retail_price, date_added, img, expiration_date, categories FROM removed_products"
                Else
                    query = "SELECT * FROM removed_products WHERE sku LIKE @search OR name LIKE @search"
                End If

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@search", "%" & Guna2TextBox13.Text & "%")

                    Dim adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)

                    ' 🧾 Display filtered data in DataGridView4
                    DataGridView4.DataSource = dt


                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading removed products: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub AddActionButtons()
        ' Check if buttons are already added (avoid duplicates)
        If Not DataGridView1.Columns.Contains("Edit") Then
            Dim editButton As New DataGridViewButtonColumn()
            With editButton
                .HeaderText = "Action"
                .Text = "✎ Edit"
                .Name = "Edit"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.Font = New Font("Segoe UI Semibold", 9.5!, FontStyle.Bold)
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.SelectionBackColor = Color.FromArgb(240, 240, 227)
                .DefaultCellStyle.SelectionForeColor = Color.Black


            End With
            DataGridView1.Columns.Add(editButton)
        End If

        ' 🔴 DELETE BUTTON
        If Not DataGridView1.Columns.Contains("Delete") Then
            Dim deleteButton As New DataGridViewButtonColumn()
            With deleteButton
                .HeaderText = ""
                .Text = "🗑 Delete"
                .Name = "Delete"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.Red
                .DefaultCellStyle.ForeColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI Semibold", 9.5!, FontStyle.Bold)
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.SelectionBackColor = Color.Red
                .DefaultCellStyle.SelectionForeColor = Color.White
            End With
            DataGridView1.Columns.Add(deleteButton)
        End If
        DataGridView1.Columns("Edit").DisplayIndex = DataGridView1.Columns.Count - 1
        DataGridView1.Columns("Delete").DisplayIndex = DataGridView1.Columns.Count - 1
    End Sub

    Private Sub DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim colName As String = DataGridView1.Columns(e.ColumnIndex).Name

        ' 🔵 If Edit button clicked
        If colName = "Edit" Then
            Dim skuValue As String = DataGridView1.Rows(e.RowIndex).Cells("sku").Value.ToString()
            loadunits()
            LoadCategories()
            LoadProductDetails(skuValue)
        End If

        ' 🔴 If Delete button clicked
        If colName = "Delete" Then
            Dim confirm As DialogResult = MessageBox.Show(
            "Are you sure you want to delete this product?",
            "Delete Confirmation",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning
        )

            If confirm = DialogResult.Yes Then
                Dim sku As String = DataGridView1.Rows(e.RowIndex).Cells("sku").Value.ToString()
                Logdelete(Label1.Text, "inventory", "Deleted Product: " & ProductName)
                Try
                    Using con As New SQLiteConnection(TAZZAS.connString)
                        con.Open()

                        Using tran = con.BeginTransaction()
                            Try
                                ' 🟢 1️⃣ Get full product details from inventory
                                Dim selectQuery As String = "SELECT * FROM inventory WHERE sku = @sku"
                                Dim row As DataRow = Nothing

                                Using cmdSelect As New SQLiteCommand(selectQuery, con)
                                    cmdSelect.Parameters.AddWithValue("@sku", sku)
                                    Using da As New SQLiteDataAdapter(cmdSelect)
                                        Dim dt As New DataTable()
                                        da.Fill(dt)
                                        If dt.Rows.Count > 0 Then
                                            row = dt.Rows(0)
                                        Else
                                            MessageBox.Show("Product not found in database.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                                            Exit Sub
                                        End If
                                    End Using
                                End Using

                                ' 🟢 2️⃣ Insert into removed_products
                                Dim insertQuery As String = "
                                INSERT INTO removed_products 
                                (sku, name, qty, price, retail_price, unit, categories, date_added, expiration_date, img)
                                VALUES 
                                (@sku, @name, @qty, @price, @retail_price, @unit, @categories, @date_added, @expiration_date, @img)
                            "

                                Using cmdInsert As New SQLiteCommand(insertQuery, con, tran)
                                    cmdInsert.Parameters.AddWithValue("@sku", row("sku"))
                                    cmdInsert.Parameters.AddWithValue("@name", row("name"))
                                    cmdInsert.Parameters.AddWithValue("@qty", row("qty"))
                                    cmdInsert.Parameters.AddWithValue("@price", row("price"))
                                    cmdInsert.Parameters.AddWithValue("@retail_price", row("retail_price"))
                                    cmdInsert.Parameters.AddWithValue("@unit", row("unit"))
                                    cmdInsert.Parameters.AddWithValue("@categories", If(IsDBNull(row("categories")), DBNull.Value, row("categories")))
                                    cmdInsert.Parameters.AddWithValue("@date_added", If(IsDBNull(row("date_added")), DBNull.Value, row("date_added")))
                                    cmdInsert.Parameters.AddWithValue("@expiration_date", If(IsDBNull(row("expiration_date")), DBNull.Value, row("expiration_date")))

                                    If Not IsDBNull(row("img")) Then
                                        cmdInsert.Parameters.AddWithValue("@img", row("img"))
                                    Else
                                        cmdInsert.Parameters.AddWithValue("@img", DBNull.Value)
                                    End If

                                    cmdInsert.ExecuteNonQuery()
                                End Using

                                ' 🔴 3️⃣ Delete from inventory
                                Dim deleteQuery As String = "DELETE FROM inventory WHERE sku = @sku"
                                Using cmdDelete As New SQLiteCommand(deleteQuery, con, tran)
                                    cmdDelete.Parameters.AddWithValue("@sku", sku)
                                    cmdDelete.ExecuteNonQuery()
                                End Using

                                tran.Commit()

                                ' 🧹 4️⃣ Remove the row from grid
                                DataGridView1.Rows.RemoveAt(e.RowIndex)

                                MessageBox.Show("Product moved to 'removed_products' and deleted successfully!",
                                            "Deleted Successfully",
                                            MessageBoxButtons.OK,
                                            MessageBoxIcon.Information)

                            Catch ex As Exception
                                tran.Rollback()
                                MessageBox.Show("Error deleting product: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                            End Try
                        End Using
                    End Using

                Catch ex As Exception
                    MessageBox.Show("Database connection error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End Try
            End If
        End If
    End Sub



    Private Sub Guna2Button5_Click(sender As Object, e As EventArgs) Handles Guna2Button5.Click
        Panel2.Show()
        ' ---- FIXED: PROPER ORDER ----
        LoadProducts()
        DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
        DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
        CREATEACC.Hide()
        Panel9.Hide()
        Panel5.Hide()
        Panel8.Hide()
        Panel1.Hide()
        Panel3.Hide()
        Panel4.Hide()
    End Sub


    Private Sub Guna2TextBox8_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox8.TextChanged
        Dim searchText As String = Guna2TextBox8.Text.Trim()

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim query As String = "
                SELECT 
                    ProductID,
                    ProductName,
                    Size,
                    Price,
                    status,
                    Category,
                    image
                FROM all_Products
                WHERE ProductName LIKE @search 
                   OR Size LIKE @search 
                   OR Price LIKE @search 
                   OR status LIKE @search 
                   OR Category LIKE @search
            "

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@search", "%" & searchText & "%")

                    Dim adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)

                    ' Display results
                    DataGridView5.DataSource = dt


                End Using
            End Using

            ' ✅ RE-ADD ACTION BUTTONS AFTER SEARCH
            AdActionButtons()

            ' ✅ PUSH BUTTONS TO THE RIGHT END
            If DataGridView5.Columns.Contains("Edit") Then
                DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
            End If

            If DataGridView5.Columns.Contains("Delete") Then
                DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
            End If

        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try
    End Sub




    Private Sub DataGridView1_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs) Handles DataGridView1.CellFormatting
        If DataGridView1.Columns(e.ColumnIndex).Name = "qty" Then
            If e.Value IsNot Nothing AndAlso IsNumeric(e.Value) Then
                Dim qty As Integer = CInt(e.Value)

                If qty = 0 Then
                    ' OUT OF STOCK
                    e.CellStyle.ForeColor = Color.Red

                ElseIf qty <= 50 Then
                    ' BELOW OR EQUAL 50
                    e.CellStyle.ForeColor = Color.Orange

                Else
                    ' ABOVE 50 (GOOD STOCK)
                    e.CellStyle.ForeColor = Color.Green   ' or Color.Blue
                End If
            End If
        End If

        If DataGridView1.Columns(e.ColumnIndex).Name = "Edit" AndAlso e.RowIndex >= 0 Then
            e.CellStyle.BackColor = Color.FromArgb(64, 64, 64)
            e.CellStyle.ForeColor = Color.White
            e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        ElseIf DataGridView1.Columns(e.ColumnIndex).Name = "Delete" AndAlso e.RowIndex >= 0 Then
            e.CellStyle.BackColor = Color.FromArgb(234, 67, 53)  ' Red
            e.CellStyle.ForeColor = Color.White
            e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        End If
    End Sub

    Private Sub Guna2ComboBox3_SelectedIndexChanged(sender As Object, e As EventArgs) Handles Guna2ComboBox3.SelectedIndexChanged

    End Sub

    Private Sub Guna2Button18_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2ContainerControl8_Click(sender As Object, e As EventArgs)

    End Sub



    Private Sub Guna2Button17_Click(sender As Object, e As EventArgs) Handles Guna2Button17.Click
        Guna2ContainerControl11.Show()
        Guna2Button22.Enabled = True
        PictureBox5.Image = Nothing
        Guna2Button19.Enabled = False
        Guna2TextBox15.Text = ""
        Guna2TextBox11.Text = ""
        Guna2TextBox14.Text = ""


        Guna2ComboBox4.SelectedIndex = -1
    End Sub

    Private Sub Guna2Button20_Click(sender As Object, e As EventArgs) Handles Guna2Button20.Click
        Guna2ContainerControl11.Hide()
        PictureBox5.Image = Nothing
        Guna2TextBox15.Text = ""
        Guna2TextBox11.Text = ""
        Guna2TextBox14.Text = ""


        Guna2ComboBox4.SelectedIndex = -1

    End Sub

    Private Sub Guna2Button22_Click(sender As Object, e As EventArgs) Handles Guna2Button22.Click
        ' --- 0. Get Data and Validate all fields ---
        Dim newProductName = Guna2TextBox15.Text.Trim
        Dim newProductSize = Guna2TextBox11.Text.Trim ' <-- Get Size here
        Dim categoryValue = Guna2ComboBox4.Text.Trim

        If String.IsNullOrWhiteSpace(newProductName) OrElse
                  String.IsNullOrWhiteSpace(Guna2ComboBox6.Text) OrElse
   String.IsNullOrWhiteSpace(newProductSize) OrElse
   String.IsNullOrWhiteSpace(Guna2TextBox14.Text) OrElse
   String.IsNullOrWhiteSpace(categoryValue) OrElse
   PictureBox5.Image Is Nothing Then

            MessageBox.Show("Please fill in all fields (including Category) and add an image.", "Missing Data", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' 1. FIX: Check for duplicate ProductName AND Size
                Dim checkQuery = "SELECT COUNT(*) FROM all_Products WHERE ProductName = @name AND Size = @size"
                Using checkCmd As New SQLiteCommand(checkQuery, con)
                    checkCmd.Parameters.AddWithValue("@name", newProductName)
                    checkCmd.Parameters.AddWithValue("@size", newProductSize) ' <-- Check Size parameter

                    Dim count As Integer = checkCmd.ExecuteScalar

                    If count > 0 Then
                        ' FIX: Display the message box if a duplicate Name + Size combination is found
                        MessageBox.Show($"Cannot add same product. A product named '{newProductName}' with size '{newProductSize}' already exists.", "Duplicate Product", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Return ' Stop the function
                    End If
                End Using

                ' 2. If no duplicate is found, proceed with insertion
                Dim sqlInsert = "INSERT INTO all_Products (ProductName, Size, Price, Category,status, image) " &
                                  "VALUES (@name, @size, @price, @category,@status, @img)"

                Using cmd As New SQLiteCommand(sqlInsert, con)
                    cmd.Parameters.AddWithValue("@name", newProductName)
                    cmd.Parameters.AddWithValue("@size", newProductSize)
                    cmd.Parameters.AddWithValue("@price", CDec(Guna2TextBox14.Text))
                    cmd.Parameters.AddWithValue("@status", Guna2ComboBox6.Text)
                    cmd.Parameters.AddWithValue("@category", categoryValue)

                    Dim ms As New MemoryStream
                    PictureBox5.Image.Save(ms, Imaging.ImageFormat.Png)
                    cmd.Parameters.AddWithValue("@img", ms.ToArray)

                    cmd.ExecuteNonQuery()

                    Guna2TextBox15.Text = ""
                    Guna2TextBox11.Text = ""
                    Guna2TextBox14.Text = ""


                    Guna2ComboBox4.SelectedIndex = -1
                    Guna2ComboBox6.SelectedIndex = -1
                    PictureBox5.Image = Nothing
                    LoadCategoriesToComboBox()
                    LoadProducts()
                    ' ---- FIXED: PROPER ORDER ----
                    DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
                    DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
                End Using
            End Using

            MessageBox.Show("Product added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

        Catch ex As Exception
            MessageBox.Show($"Error adding product: {ex.Message}", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub Guna2ContainerControl15_Click(sender As Object, e As EventArgs) Handles Guna2ContainerControl15.Click

    End Sub

    Private Sub Guna2Button6_Click(sender As Object, e As EventArgs) Handles Guna2Button6.Click
        LoadSoldProducts()
        Panel3.Show()
        Panel9.Hide()
        Panel8.Hide()
        Panel1.Hide()
        CREATEACC.Hide()
        Panel4.Hide()
        Panel5.Hide()
        Panel2.Hide()
    End Sub

    Private Sub Guna2Button16_Click(sender As Object, e As EventArgs) Handles Guna2Button16.Click
        Panel9.Hide()
        CREATEACC.Hide()
        Panel8.Hide()
        Panel1.Hide()
        Panel2.Hide()
        Panel3.Hide()
        Panel4.Hide()
        Panel5.Show()
    End Sub

    Private Sub Guna2Button18_Click_1(sender As Object, e As EventArgs) Handles Guna2Button18.Click
        Panel9.Hide()
        Panel8.Hide()
        Panel1.Hide()
        Panel2.Hide()
        Panel3.Hide()
        Panel4.Hide()
        Panel5.Hide()
        CREATEACC.Show()
        CREATEACC.Location = Guna2ContainerControl1.Location
    End Sub

    Private Sub Guna2Button14_Click(sender As Object, e As EventArgs) Handles Guna2Button14.Click
        Try
            ' Get the selected date range from the pickers
            Dim fromDate = Guna2DateTimePicker6.Value.Date
            Dim toDate = Guna2DateTimePicker7.Value.Date.AddDays(1).AddSeconds(-1) ' Include the whole day

            Using con As New SQLiteConnection(connString)
                con.Open()

                ' Get all rows from the table
                Dim sql = "SELECT sold_id, product_name, quantity, unit, price, add_on, add_on_price, total_Price, time_and_date FROM soldproducts"
                Using cmd As New SQLiteCommand(sql, con)
                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable
                        da.Fill(dt)

                        ' Filter rows in VB.NET
                        Dim filteredRows = dt.AsEnumerable.Where(Function(r)
                                                                     Dim dtValue As Date
                                                                     Dim strDate = r.Field(Of String)("time_and_date")

                                                                     ' Try parsing both formats: with and without space before AM/PM
                                                                     If Date.TryParseExact(strDate, "MMM dd yyyy h:mmtt", Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, dtValue) _
                           OrElse Date.TryParseExact(strDate, "MMM dd yyyy h:mm tt", Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, dtValue) Then
                                                                         ' Compare if it is within the selected range
                                                                         Return dtValue >= fromDate AndAlso dtValue <= toDate
                                                                     End If

                                                                     Return False
                                                                 End Function)

                        ' Bind filtered rows to DataGridView
                        If filteredRows.Any Then
                            DataGridView6.DataSource = filteredRows.CopyToDataTable
                        Else
                            DataGridView6.DataSource = Nothing
                        End If
                    End Using
                End Using
            End Using
            With DataGridView6
                ' 🖼️ Row and column sizing
                .RowTemplate.Height = 100 ' more height for better image visibility
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230) ' light violet-gray grid lines

                ' 🖼️ Configure image column if exists
                If .Columns.Contains("image") Then
                    Dim imgCol = CType(.Columns("image"), DataGridViewImageColumn)
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom
                End If

                ' 🎨 Header Style
                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                .ColumnHeadersHeight = 45
                .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter

                ' ✨ Row Style
                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Regular)
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black


                ' 🧭 General Grid Settings
                .AllowUserToAddRows = False
                .ReadOnly = True
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .BackgroundColor = Color.White
                .BorderStyle = BorderStyle.FixedSingle
                .CellBorderStyle = DataGridViewCellBorderStyle.Single
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .AutoGenerateColumns = False

                ' 🧭 Fill the table: make all columns take up full width and rows adjust to table height
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                ' 🧭 Scrollbars & Interaction
                .ScrollBars = ScrollBars.Both
                .MultiSelect = False
                .AllowUserToResizeRows = False
                .AllowUserToResizeColumns = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error filtering: " & ex.Message)
        End Try
    End Sub


    Private Sub Guna2ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles Guna2ComboBox1.SelectedIndexChanged
        FilterSoldProductsByRange()
    End Sub

    Private Sub Guna2TextBox16_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox16.TextChanged
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim keyword = "%" & Guna2TextBox16.Text & "%"

                Dim sql =
                    "SELECT sold_id, product_name, quantity, unit, price, add_on, add_on_price, total_Price, time_and_date 
                 FROM soldproducts
                 WHERE product_name LIKE @key
                 OR unit LIKE @key
                 OR add_on LIKE @key
                 OR time_and_date LIKE @key
                 ORDER BY sold_id DESC;"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@key", keyword)

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable
                        da.Fill(dt)
                        DataGridView6.DataSource = dt
                    End Using
                End Using

            End Using


        Catch ex As Exception
            MessageBox.Show("Search Error: " & ex.Message)
        End Try
    End Sub

    Private Sub Guna2Button21_Click(sender As Object, e As EventArgs) Handles Guna2Button21.Click
        Panel4.Show()
        Panel9.Hide()
        Panel8.Hide()
        Panel1.Hide()
        Panel2.Hide()
        CREATEACC.Hide()
        Panel3.Hide()
        Panel5.Hide()
    End Sub

    Private Sub Guna2TextBox17_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox17.TextChanged
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim keyword = "%" & Guna2TextBox17.Text & "%"

                Dim sql =
            "SELECT cancel_id, cancel_date, canceled_by, cancellation_reason,
                    customer_name, total_amount, has_coffee_item,
                    has_chicken_rice_item, items_description
             FROM canceled_order
             WHERE cancel_id LIKE @key
                OR canceled_by LIKE @key
                OR cancellation_reason LIKE @key
                OR customer_name LIKE @key
                OR items_description LIKE @key
             ORDER BY cancel_id DESC;"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@key", keyword)

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable
                        da.Fill(dt)
                        DataGridView7.DataSource = dt
                    End Using
                End Using
            End Using

            ' ---------------- GRID STYLING ----------------
            With DataGridView7
                .RowTemplate.Height = 40
                .RowHeadersVisible = False
                .GridColor = Color.FromArgb(210, 210, 230)

                .EnableHeadersVisualStyles = False
                .ColumnHeadersDefaultCellStyle.BackColor = Color.Black
                .ColumnHeadersDefaultCellStyle.ForeColor = Color.White
                .ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI Semibold", 10.5!, FontStyle.Bold)
                .ColumnHeadersHeight = 45

                .DefaultCellStyle.BackColor = Color.White
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black


                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                .AllowUserToAddRows = False
                .ReadOnly = True
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            End With



        Catch ex As Exception
            MessageBox.Show("Search Error: " & ex.Message)
        End Try

    End Sub

    Private Sub PictureBox3_Click_1(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2Button24_Click(sender As Object, e As EventArgs) Handles Guna2Button24.Click
        Try
            ' Create a file dialog to choose an image
            Using openFileDialog As New OpenFileDialog
                openFileDialog.Title = "Select Product Image"
                openFileDialog.Filter = "Image Files|*.jpg;*.jpeg;*.png;*.bmp;*.gif"

                ' If the user selects an image and clicks OK
                If openFileDialog.ShowDialog = DialogResult.OK Then
                    ' Display the image in PictureBox3
                    PictureBox5.Image = Image.FromFile(openFileDialog.FileName)

                    ' Adjust image layout (optional)
                    PictureBox5.SizeMode = PictureBoxSizeMode.Zoom
                End If
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading image: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function ImageToBytes(pb As PictureBox) As Byte()
        If pb.Image Is Nothing Then Return Nothing
        Using ms As New MemoryStream()
            pb.Image.Save(ms, Imaging.ImageFormat.Png)
            Return ms.ToArray()
        End Using
    End Function


    ' ============================================================
    ' ADD EDIT & DELETE BUTTONS TO DATAGRIDVIEW5
    ' ============================================================
    Private Sub AdActionButtons()

        ' ---- EDIT BUTTON ----
        If Not DataGridView5.Columns.Contains("Edit") Then
            Dim editButton As New DataGridViewButtonColumn()
            With editButton
                .HeaderText = "Action"
                .Text = "✎ Edit"
                .Name = "Edit"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.LightGray
                .DefaultCellStyle.ForeColor = Color.Black
                .DefaultCellStyle.Font = New Font("Segoe UI Semibold", 9.5!, FontStyle.Bold)
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.SelectionBackColor = Color.Gainsboro
                .DefaultCellStyle.SelectionForeColor = Color.Black
            End With
            DataGridView5.Columns.Add(editButton)
        End If

        ' ---- DELETE BUTTON ----
        If Not DataGridView5.Columns.Contains("Delete") Then
            Dim deleteButton As New DataGridViewButtonColumn()
            With deleteButton
                .HeaderText = ""
                .Text = "🗑 Delete"
                .Name = "Delete"
                .UseColumnTextForButtonValue = True
                .Width = 85
                .FlatStyle = FlatStyle.Popup
                .DefaultCellStyle.BackColor = Color.Red
                .DefaultCellStyle.ForeColor = Color.White
                .DefaultCellStyle.Font = New Font("Segoe UI Semibold", 9.5!, FontStyle.Bold)
                .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                .DefaultCellStyle.SelectionBackColor = Color.FromArgb(200, 35, 51)
                .DefaultCellStyle.SelectionForeColor = Color.White
            End With
            DataGridView5.Columns.Add(deleteButton)
        End If

        ' ---- FIXED: PROPER ORDER ----
        DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
        DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1

    End Sub


    ' ============================================================
    ' LOAD PRODUCT DETAILS FOR EDITING
    ' ============================================================
    Private Sub LoadProductsDetails(searchKeyword As String)

        Guna2Button22.Enabled = False

        If String.IsNullOrWhiteSpace(searchKeyword) Then
            MessageBox.Show("Please enter a product name or ID to search.", "Warning")
            Guna2ContainerControl11.Visible = False
            Exit Sub
        End If

        Try
            Using con As New SQLiteConnection(TAZZAS.connString)
                con.Open()

                Dim query As String =
                "SELECT * FROM all_Products 
                 WHERE ProductID = @id 
                 OR ProductName LIKE '%' || @id || '%'"

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@id", searchKeyword)

                    Dim dt As New DataTable()
                    Using adapter As New SQLiteDataAdapter(cmd)
                        adapter.Fill(dt)
                    End Using

                    If dt.Rows.Count = 0 Then
                        MessageBox.Show("No product record found.", "Product Search")
                        ProductIDToUpdate = -1
                        Guna2ContainerControl11.Visible = False
                        Exit Sub
                    End If

                    ' We have data
                    Dim row = dt.Rows(0)

                    ' Safety check: ProductID must exist and not be NULL
                    If Not dt.Columns.Contains("ProductID") Then
                        MessageBox.Show("The column 'ProductID' does not exist in the database.", "Error")
                        ProductIDToUpdate = -1
                        Exit Sub
                    End If

                    If IsDBNull(row("ProductID")) Then
                        MessageBox.Show("ProductID is NULL in this record.", "Error")
                        ProductIDToUpdate = -1
                        Exit Sub
                    End If

                    ProductIDToUpdate = Convert.ToInt32(row("ProductID"))
                    Guna2Button22.Enabled = False

                    ' Fill fields
                    Guna2TextBox15.Text = row("ProductName").ToString()
                    Guna2TextBox11.Text = row("Size").ToString()
                    Guna2TextBox14.Text = row("Price").ToString()


                    If Not IsDBNull(row("Category")) Then
                        Guna2ComboBox4.Text = row("Category").ToString()
                    End If

                    If Not IsDBNull(row("status")) Then
                        Guna2ComboBox6.Text = row("status").ToString()
                    End If

                    ' Load image
                    If Not IsDBNull(row("image")) Then
                        Dim arrImage = CType(row("image"), Byte())
                        Using mstream As New MemoryStream(arrImage)
                            PictureBox5.Image = Image.FromStream(mstream)
                        End Using
                    Else
                        PictureBox5.Image = Nothing
                    End If

                    Guna2ContainerControl11.Visible = True
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message, "Database Error")
        End Try
    End Sub


    ' ============================================================
    ' HANDLE EDIT/DELETE BUTTON CLICKS
    ' ============================================================
    Private Sub DataGridView5_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) _
    Handles DataGridView5.CellContentClick

        If e.RowIndex < 0 Then Exit Sub

        Dim colName As String = DataGridView5.Columns(e.ColumnIndex).Name

        ' --------------------------------------------------------
        ' EDIT BUTTON
        ' --------------------------------------------------------
        If colName = "Edit" Then

            Dim productID As String = DataGridView5.Rows(e.RowIndex).Cells("ProductID").Value.ToString()

            Guna2ContainerControl11.Visible = True
            Guna2Button19.Enabled = True
            Guna2Button22.Enabled = False

            LoadCategoriesToComboBox()
            LoadProductsDetails(productID)
            LoadProducts() ' Refresh DataGridView
            DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
            DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
            Exit Sub
        End If

        ' --------------------------------------------------------
        ' DELETE BUTTON
        ' --------------------------------------------------------
        If colName = "Delete" Then

            Dim productID As Integer = CInt(DataGridView5.Rows(e.RowIndex).Cells("ProductID").Value)
            Dim productName As String = DataGridView5.Rows(e.RowIndex).Cells("ProductName").Value.ToString()

            If MessageBox.Show(
            $"Delete product '{productName}' (ID {productID})?",
            "Confirm Delete",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning
        ) = DialogResult.Yes Then

                DeleteProduct(productID)
                LoadProducts() ' Refresh DataGridView
                DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
                DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
            End If

        End If

    End Sub


    ' ============================================================
    ' DELETE PRODUCT
    ' ============================================================
    Private Sub DeleteProduct(productID As Integer)
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                Dim query As String = "DELETE FROM all_Products WHERE ProductID = @id"

                Using cmd As New SQLiteCommand(query, con)
                    cmd.Parameters.AddWithValue("@id", productID)
                    cmd.ExecuteNonQuery()
                End Using

            End Using

            MessageBox.Show($"Product ID {productID} deleted successfully.", "Deleted")

        Catch ex As Exception
            MessageBox.Show("Error deleting product: " & ex.Message, "Database Error")
        End Try
    End Sub



    Private Sub Guna2Button19_Click(sender As Object, e As EventArgs) Handles Guna2Button19.Click

        ' --- 0. Get Data and Validate all fields ---
        Dim newProductName = Guna2TextBox15.Text.Trim
        Dim newProductSize = Guna2TextBox11.Text.Trim
        Dim categoryValue = Guna2ComboBox4.Text.Trim

        If String.IsNullOrWhiteSpace(newProductName) OrElse
       String.IsNullOrWhiteSpace(newProductSize) OrElse
           String.IsNullOrWhiteSpace(Guna2ComboBox6.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox14.Text) OrElse
       String.IsNullOrWhiteSpace(categoryValue) OrElse
       PictureBox5.Image Is Nothing Then

            MessageBox.Show("Please fill in all fields (including Category) and add an image.",
                        "Missing Data", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' --- 1. Check for duplicate ProductName + Size excluding the current ProductID ---
                Dim checkQuery = "SELECT COUNT(*) FROM all_Products " &
                                       "WHERE ProductName = @name AND Size = @size AND ProductID <> @id"

                Using checkCmd As New SQLiteCommand(checkQuery, con)
                    checkCmd.Parameters.AddWithValue("@name", newProductName)
                    checkCmd.Parameters.AddWithValue("@size", newProductSize)
                    checkCmd.Parameters.AddWithValue("@id", ProductIDToUpdate)

                    Dim count As Integer = checkCmd.ExecuteScalar

                    If count > 0 Then
                        MessageBox.Show($"Cannot update. A product named '{newProductName}' with size '{newProductSize}' already exists.",
                                    "Duplicate Product", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Return
                    End If
                End Using

                ' --- 2. Proceed with update ---
                Dim sqlUpdate = "UPDATE all_Products SET " &
                                      "ProductName = @name, " &
                                      "Size = @size, " &
                                      "Price = @price, " &
                                      "Category = @category, " &
                                      "status = @status, " &
                                      "image = @img " &
                                      "WHERE ProductID = @id"

                Using cmd As New SQLiteCommand(sqlUpdate, con)
                    cmd.Parameters.AddWithValue("@name", newProductName)
                    cmd.Parameters.AddWithValue("@size", newProductSize)
                    cmd.Parameters.AddWithValue("@price", CDec(Guna2TextBox14.Text))

                    cmd.Parameters.AddWithValue("@category", categoryValue)
                    cmd.Parameters.AddWithValue("@status", Guna2ComboBox6.Text)
                    ' Convert image to byte array
                    Dim ms As New MemoryStream
                    PictureBox5.Image.Save(ms, Imaging.ImageFormat.Png)
                    cmd.Parameters.AddWithValue("@img", ms.ToArray)

                    cmd.Parameters.AddWithValue("@id", ProductIDToUpdate)
                    cmd.ExecuteNonQuery()
                End Using

                ' --- 3. Refresh UI ---
                ' Reload DataGridView
                MessageBox.Show("Product updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

                ' Clear input fields
                Guna2TextBox15.Text = ""
                Guna2TextBox11.Text = ""
                Guna2TextBox14.Text = ""

                Guna2ComboBox4.SelectedIndex = -1
                Guna2ComboBox6.SelectedIndex = -1
                PictureBox5.Image = Nothing
                LoadCategoriesToComboBox()
                LoadProducts()
                ' ---- FIXED: PROPER ORDER ----
                DataGridView5.Columns("Edit").DisplayIndex = DataGridView5.Columns.Count - 2
                DataGridView5.Columns("Delete").DisplayIndex = DataGridView5.Columns.Count - 1
            End Using

        Catch ex As Exception
            MessageBox.Show($"Error updating product: {ex.Message}", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub DataGridView8_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView8.CellContentClick

    End Sub

    Private Sub Panel5_Paint(sender As Object, e As PaintEventArgs) Handles Panel5.Paint

    End Sub

    Private Sub Guna2TextBox10_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox10.TextChanged
        Try
            Using con As New SQLiteConnection(connString)
                con.Open()

                ' 🔹 Get keyword directly from Guna2TextBox10
                Dim keyword As String = "%" & Guna2TextBox10.Text & "%"

                Dim sql As String =
                    "SELECT attendance_id, date, name, time, timestamp
             FROM attendance_simple
             WHERE attendance_id LIKE @key
                OR date LIKE @key
                OR name LIKE @key
                OR time LIKE @key
                OR timestamp LIKE @key
             ORDER BY attendance_id DESC;"

                Using cmd As New SQLiteCommand(sql, con)
                    cmd.Parameters.AddWithValue("@key", keyword)

                    Using da As New SQLiteDataAdapter(cmd)
                        Dim dt As New DataTable
                        da.Fill(dt)
                        DataGridView8.DataSource = dt
                    End Using
                End Using
            End Using

            ' ---------------- GRID STYLING ----------------

        Catch ex As Exception
            MessageBox.Show("Search Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub Guna2Button26_Click(sender As Object, e As EventArgs) Handles Guna2Button26.Click
        Guna2ContainerControl18.Hide()
    End Sub

    Private Sub Guna2Button25_Click(sender As Object, e As EventArgs) Handles Guna2Button25.Click
        Guna2ContainerControl18.Show()
        LoadActivityLogs()
    End Sub

    Private Sub Guna2TextBox4_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Guna2TextBox4.KeyPress
        If Char.IsControl(e.KeyChar) Then
            Return

        End If
        If Not Char.IsDigit(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub

    Private Sub Guna2TextBox5_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Guna2TextBox5.KeyPress
        If Char.IsControl(e.KeyChar) Then
            Return

        End If
        If Not Char.IsDigit(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub

    Private Sub Guna2TextBox7_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Guna2TextBox7.KeyPress
        If Char.IsControl(e.KeyChar) Then
            Return

        End If
        If Not Char.IsDigit(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub

    Private Sub Guna2TextBox5_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox5.TextChanged

    End Sub

    Private Sub Guna2TextBox14_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Guna2TextBox14.KeyPress
        If Char.IsControl(e.KeyChar) Then
            Return

        End If
        If Not Char.IsDigit(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub

    Private Sub Panel2_Paint(sender As Object, e As PaintEventArgs) Handles Panel2.Paint

    End Sub



    Private Sub Guna2Button27_Click(sender As Object, e As EventArgs) Handles Guna2Button27.Click
        Guna2ContainerControl19.Show()
    End Sub

    Private Sub Guna2Button30_Click(sender As Object, e As EventArgs) Handles Guna2Button30.Click
        Guna2ContainerControl19.Hide()
    End Sub

    Private Sub Guna2Button31_Click(sender As Object, e As EventArgs) Handles Guna2Button31.Click
        Try
            ' ------------------ VALIDATIONS ------------------
            Dim employeeName As String = Guna2TextBox18.Text.Trim()
            Dim timeTextRaw As String = Guna2TextBox12.Text.Trim()
            Dim attendanceType As String = If(Guna2ComboBox8.SelectedIndex <> -1, Guna2ComboBox8.Text.Trim().ToUpper(), "")

            ' Required fields
            If String.IsNullOrWhiteSpace(employeeName) Then
                MessageBox.Show("Employee name is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If String.IsNullOrWhiteSpace(timeTextRaw) Then
                MessageBox.Show("Time is required (ex: 8:05 AM).", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If String.IsNullOrWhiteSpace(attendanceType) Then
                MessageBox.Show("Please select TIME IN or TIME OUT.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            ' Validate time format strictly: h:mm tt
            Dim enteredTime As DateTime
            If Not DateTime.TryParseExact(timeTextRaw, "h:mm tt", System.Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, enteredTime) Then
                MessageBox.Show("Invalid time format. Example: 8:05 AM or 8:00 PM", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim today As String = Guna2DateTimePicker5.Value.ToString("yyyy-MM-dd")
            Dim timeText As String = enteredTime.ToString("h:mm tt")

            Using con As New SQLiteConnection(connString)
                con.Open()

                ' ------------------ CHECK EMPLOYEE EXISTS ------------------
                ' ------------------ CHECK EMPLOYEE EXISTS AND ROLE ------------------
                Dim userRole As String = ""

                Using cmd As New SQLiteCommand("SELECT ROLE FROM USERS WHERE USERNAME=@u;", con)
                    cmd.Parameters.AddWithValue("@u", employeeName)

                    Dim result = cmd.ExecuteScalar()

                    If result Is Nothing Then
                        MessageBox.Show("Employee not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Exit Sub
                    End If

                    userRole = result.ToString().Trim().ToUpper()

                    ' ❌ BLOCK CASHIER & ADMIN
                    If userRole <> "EMPLOYEE" Then
                        MessageBox.Show("Only EMPLOYEE role can record attendance.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Exit Sub
                    End If
                End Using

                ' ------------------ CHECK EXISTING ATTENDANCE ------------------
                Dim existingTimeIn As Boolean = False
                Dim existingTimeOut As Boolean = False

                Using cmd As New SQLiteCommand(
                "SELECT timestamp FROM attendance_simple 
                 WHERE name=@n AND date=@d;", con)
                    cmd.Parameters.AddWithValue("@n", employeeName)
                    cmd.Parameters.AddWithValue("@d", today)

                    Using reader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim ts As String = reader("timestamp").ToString().Trim().ToUpper()
                            If ts = "TIME IN" Then existingTimeIn = True
                            If ts = "TIME OUT" Then existingTimeOut = True
                        End While
                    End Using
                End Using

                ' ------------------ VALIDATE INSERT RULES ------------------
                If attendanceType = "TIME IN" And existingTimeIn Then
                    MessageBox.Show("TIME IN already exists today for this employee. Only TIME OUT is allowed.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If

                If attendanceType = "TIME OUT" And Not existingTimeIn Then
                    MessageBox.Show("Cannot record TIME OUT before TIME IN.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If

                If attendanceType = "TIME OUT" And existingTimeOut Then
                    MessageBox.Show("TIME OUT already recorded today for this employee.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If

                ' ------------------ STATUS LOGIC ------------------
                Dim status As Object = Nothing  ' Use Object for DBNull
                Dim insertQuery As String = "INSERT INTO attendance_simple (date, name, time, timestamp, status) VALUES (@date, @name, @time, @ts, @status);"

                If attendanceType = "TIME IN" Then
                    Dim standardTime As New TimeSpan(8, 0, 0) ' 8:00 AM
                    If enteredTime.TimeOfDay > standardTime Then
                        status = "Late"
                    Else
                        status = "Not Late"   ' Use "Not Late" exactly as DB expects
                    End If
                ElseIf attendanceType = "TIME OUT" Then
                    status = "Complete"      ' Use "Completed" exactly as DB expects
                End If

                Using cmd As New SQLiteCommand(insertQuery, con)
                    cmd.Parameters.AddWithValue("@date", today)
                    cmd.Parameters.AddWithValue("@name", employeeName)
                    cmd.Parameters.AddWithValue("@time", timeText)
                    cmd.Parameters.AddWithValue("@ts", attendanceType)
                    cmd.Parameters.AddWithValue("@status", status)

                    cmd.ExecuteNonQuery()
                End Using


                ' ------------------ CLEAR FIELDS ------------------
                Guna2TextBox18.Clear()
                Guna2TextBox12.Clear()
                Guna2ComboBox8.SelectedIndex = -1
                Guna2DateTimePicker5.Value = DateTime.Now

                LoadAttendance()

                ' ------------------ SHOW MESSAGE ------------------
                Dim msg As String = $"Attendance Recorded{vbCrLf}Name: {employeeName}{vbCrLf}Type: {attendanceType}{vbCrLf}Time: {timeText}"
                If attendanceType = "TIME IN" Then
                    msg = $"Attendance Recorded{vbCrLf}Name: {employeeName}{vbCrLf}Type: {attendanceType}{vbCrLf}Status: {status}{vbCrLf}Time: {timeText}"
                End If

                MessageBox.Show(msg, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            End Using

        Catch ex As Exception
            MessageBox.Show("Attendance Error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub




    Private Sub Guna2Button29_Click(sender As Object, e As EventArgs) Handles Guna2Button29.Click
        Guna2ContainerControl20.Show()
    End Sub

    Private Sub Guna2Button32_Click(sender As Object, e As EventArgs) Handles Guna2Button32.Click
        Guna2ContainerControl20.Hide()
    End Sub
    Private Sub SearchPettyCash()
        Dim searchText As String = Guna2TextBox9.Text.Trim()
        Dim query As String

        If String.IsNullOrEmpty(searchText) Then
            ' Show all records if search box is empty
            query = "SELECT Id, Amount, Description, CashierName, DateAdded " &
                "FROM PettyCash " &
                "ORDER BY DateAdded DESC"
        Else
            ' Filter by CashierName or Description
            query = "SELECT Id, Amount, Description, CashierName, DateAdded " &
                "FROM PettyCash " &
                "WHERE CashierName LIKE @search OR Description LIKE @search " &
                "ORDER BY DateAdded DESC"
        End If

        Using conn As New SQLiteConnection(TAZZAS.connString)
            Using cmd As New SQLiteCommand(query, conn)
                If Not String.IsNullOrEmpty(searchText) Then
                    cmd.Parameters.AddWithValue("@search", "%" & searchText & "%")
                End If

                Dim adapter As New SQLiteDataAdapter(cmd)
                Dim table As New DataTable()
                adapter.Fill(table)
                DataGridView10.DataSource = table

                ' Format Amount column as Philippine Peso
                If DataGridView10.Columns.Contains("Amount") Then
                    Dim phCurrency As CultureInfo = CultureInfo.CreateSpecificCulture("en-PH")
                    DataGridView10.Columns("Amount").DefaultCellStyle.Format = "C2"
                    DataGridView10.Columns("Amount").DefaultCellStyle.FormatProvider = phCurrency
                End If

                ' Format DateAdded
                If DataGridView10.Columns.Contains("DateAdded") Then
                    DataGridView10.Columns("DateAdded").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"
                End If
            End Using
        End Using
    End Sub


    Private Sub Guna2TextBox9_TextChanged(sender As Object, e As EventArgs) Handles Guna2TextBox9.TextChanged
        SearchPettyCash()
    End Sub

    Private Sub Panel9_Paint(sender As Object, e As PaintEventArgs) Handles Panel9.Paint

    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Dim now As DateTime = DateTime.Now
        Dim today As Date = Date.Today

        Dim time8AM As DateTime = today.AddHours(8)
        Dim time1PM As DateTime = today.AddHours(13)

        ' Reset counters every midnight
        If now.Hour = 0 AndAlso now.Minute = 0 Then
            backupDone8AM = False
            backupDone1PM = False
        End If

        ' 🔵 BACKUP at exactly 8:00 AM
        If now.Hour = time8AM.Hour AndAlso now.Minute = time8AM.Minute AndAlso backupDone8AM = False Then
            BackupDatabase()
            backupDone8AM = True
        End If

        ' 🔴 BACKUP at exactly 1:00 PM
        If now.Hour = time1PM.Hour AndAlso now.Minute = time1PM.Minute AndAlso backupDone1PM = False Then
            BackupDatabase()
            backupDone1PM = True
        End If
    End Sub

    Public Sub BackupDatabase()
        Try
            ' Get actual database path
            Dim sourcePath As String = TAZZAS.connString.Replace("Data Source=", "").Split(";"c)(0) ' removes extra params if any

            ' Backup folder in Documents, safe for all users
            Dim backupFolder As String = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "TAZZAS_Backup")
            If Not Directory.Exists(backupFolder) Then
                Directory.CreateDirectory(backupFolder)
            End If

            ' Backup file name
            Dim backupFile As String = Path.Combine(backupFolder, "TAZZAS_Backup_" & DateTime.Now.ToString("yyyyMMdd_HHmmss") & ".db")

            ' Copy database
            File.Copy(sourcePath, backupFile, True)

            MessageBox.Show("Backup created at: " & backupFile, "Backup Successful", MessageBoxButtons.OK, MessageBoxIcon.Information)

        Catch ex As Exception
            MessageBox.Show("Error creating backup: " & ex.Message, "Backup Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub Guna2Button33_Click(sender As Object, e As EventArgs) Handles Guna2Button33.Click
        ShowBackupRestoreDialog()
    End Sub
    Private scannedData As String = ""
    Private lastKeystroke As DateTime

    Private Sub DASH_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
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

    ' Focus logic: always focus Guna2TextBox20 unless another textbox is focused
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
    Private Sub CheckFocus(ctrls As Control.ControlCollection, ByRef focused As Boolean)
        For Each ctrl As Control In ctrls
            If TypeOf ctrl Is TextBoxBase AndAlso ctrl.Focused Then
                focused = True
                Exit Sub
            End If
            ' Recursively check child controls
            If ctrl.HasChildren Then
                CheckFocus(ctrl.Controls, focused)
                If focused Then Exit Sub
            End If
        Next
    End Sub

    Private Sub Guna2TextBox20_TextChanged(sender As Object, e As EventArgs)

    End Sub

    Private Sub Label50_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Panel17_Paint(sender As Object, e As PaintEventArgs)

    End Sub

    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click

    End Sub

    Private Sub PictureBox13_Click(sender As Object, e As EventArgs) Handles PictureBox13.Click

    End Sub

    Private Sub Label1_Click(sender As Object, e As EventArgs) Handles Label1.Click

    End Sub


    Private Sub UpdateAdminNameInAllPanels(adminName As String)
        ' Update Label1 (main admin display)
        Label1.Text = adminName

        ' Update other labels in different panels
        Label55.Text = adminName   ' If you have labels in Panel1

        ' Update in group boxes or other containers
        For Each ctrl As Control In Panel1.Controls
            If TypeOf ctrl Is Label AndAlso ctrl.Name.StartsWith("Label1") Then
                ctrl.Text = adminName
            End If
        Next

        For Each ctrl As Control In Panel2.Controls
            If TypeOf ctrl Is Label AndAlso ctrl.Name.StartsWith("Label1") Then
                ctrl.Text = adminName
            End If
        Next

        ' Add similar loops for other panels
    End Sub

    Private Sub PictureBox24_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2DateTimePicker6_ValueChanged(sender As Object, e As EventArgs) Handles Guna2DateTimePicker6.ValueChanged

    End Sub

    Private Sub Label69_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2ContainerControl17_Click(sender As Object, e As EventArgs) Handles Guna2ContainerControl17.Click

    End Sub

    Private Sub Guna2Shapes1_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2TextBox22_TextChanged(sender As Object, e As EventArgs)

    End Sub

    Private Sub Guna2Button34_Click(sender As Object, e As EventArgs) Handles Guna2Button34.Click
        Guna2ContainerControl21.Visible = True
    End Sub

    Private Sub Guna2Button36_Click(sender As Object, e As EventArgs) Handles Guna2Button36.Click
        Guna2ContainerControl21.Visible = False
    End Sub

    Private Sub Panel7_Paint(sender As Object, e As PaintEventArgs) Handles Panel7.Paint

    End Sub

    Private Sub Label74_Click(sender As Object, e As EventArgs) Handles Label74.Click

    End Sub

    Private Sub Guna2Button38_Click(sender As Object, e As EventArgs) Handles Guna2Button38.Click
        ' 1. Validate empty fields including status
        If String.IsNullOrWhiteSpace(Guna2TextBox24.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox23.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox22.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox21.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox7.Text) Then

            MessageBox.Show("Please fill in all fields, including status.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 2. Open SQLite connection
        Using con As New SQLiteConnection(connString)
            con.Open()

            ' 3. Validate that the name doesn't already exist
            Dim checkSql As String = "SELECT COUNT(*) FROM ads_on WHERE adds_on = @name"
            Using cmd As New SQLiteCommand(checkSql, con)
                cmd.Parameters.AddWithValue("@name", Guna2TextBox24.Text.Trim())
                Dim count As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                If count > 0 Then
                    MessageBox.Show("An Add Ons with this name already exists.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If
            End Using

            ' 4. Insert new ad including Status
            Dim insertSql As String = "INSERT INTO ads_on (adds_on, price, unit, quantity, expiration_date, status) " &
                                  "VALUES (@name, @price, @unit, @quantity, @expiration_date, @status)"
            Using cmd As New SQLiteCommand(insertSql, con)
                cmd.Parameters.AddWithValue("@name", Guna2TextBox24.Text.Trim())
                cmd.Parameters.AddWithValue("@price", Convert.ToDouble(Guna2TextBox23.Text.Trim()))
                cmd.Parameters.AddWithValue("@unit", Guna2TextBox22.Text.Trim())
                cmd.Parameters.AddWithValue("@quantity", Convert.ToInt32(Guna2TextBox21.Text.Trim()))
                cmd.Parameters.AddWithValue("@expiration_date", Guna2DateTimePicker8.Value.ToString("yyyy-MM-dd"))
                cmd.Parameters.AddWithValue("@status", Guna2ComboBox7.Text.Trim())

                cmd.ExecuteNonQuery()
            End Using

            ' 5. Refresh DataGridView
            Dim selectSql As String = "SELECT * FROM ads_on"
            Using cmd As New SQLiteCommand(selectSql, con)
                Using adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)
                    DataGridView11.DataSource = dt
                End Using
            End Using
        End Using

        ' 6. Clear input fields
        Guna2TextBox21.Clear()
        Guna2TextBox22.Clear()
        Guna2TextBox23.Clear()
        Guna2TextBox24.Clear()
        Guna2ComboBox7.SelectedIndex = -1

        ' 7. Show success message
        MessageBox.Show("Add Ons saved successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub


    Private Sub DataGridView11_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView11.CellContentClick
        If e.RowIndex >= 0 Then
            Dim row As DataGridViewRow = DataGridView11.Rows(e.RowIndex)

            ' Populate textboxes with values from the selected row
            Guna2TextBox25.Text = row.Cells("ads_id").Value.ToString()        ' ADS_ID
            Guna2TextBox24.Text = row.Cells("adds_on").Value.ToString()       ' NAME
            Guna2TextBox23.Text = row.Cells("price").Value.ToString()         ' PRICE
            Guna2TextBox22.Text = row.Cells("unit").Value.ToString()          ' UNIT
            Guna2TextBox21.Text = row.Cells("quantity").Value.ToString()
            Guna2ComboBox7.Text = row.Cells("Status").Value.ToString() ' QUANTITY
            Guna2DateTimePicker8.Value = DateTime.Parse(row.Cells("expiration_date").Value.ToString()) ' EXPIRATION DATE
        End If

    End Sub

    Private Sub Guna2Button35_Click(sender As Object, e As EventArgs) Handles Guna2Button35.Click
        ' 1. Validate empty fields including status
        If String.IsNullOrWhiteSpace(Guna2TextBox24.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox23.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox22.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2TextBox21.Text) OrElse
       String.IsNullOrWhiteSpace(Guna2ComboBox7.Text) Then

            MessageBox.Show("Please fill in all fields, including status.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 2. Open SQLite connection
        Using con As New SQLiteConnection(connString)
            con.Open()

            ' 3. Validate that the updated name doesn't already exist in another record
            Dim checkSql As String = "SELECT COUNT(*) FROM ads_on WHERE adds_on = @name AND ads_id != @id"
            Using cmd As New SQLiteCommand(checkSql, con)
                cmd.Parameters.AddWithValue("@name", Guna2TextBox24.Text.Trim())
                cmd.Parameters.AddWithValue("@id", Convert.ToInt32(Guna2TextBox25.Text.Trim()))
                Dim count As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                If count > 0 Then
                    MessageBox.Show("An Add Ons with this name already exists.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If
            End Using

            ' 4. Update the ad including status
            Dim updateSql As String = "UPDATE ads_on SET adds_on=@name, price=@price, unit=@unit, quantity=@quantity, expiration_date=@expiration_date, status=@status " &
                                  "WHERE ads_id=@id"
            Using cmd As New SQLiteCommand(updateSql, con)
                cmd.Parameters.AddWithValue("@name", Guna2TextBox24.Text.Trim())
                cmd.Parameters.AddWithValue("@price", Convert.ToDouble(Guna2TextBox23.Text.Trim()))
                cmd.Parameters.AddWithValue("@unit", Guna2TextBox22.Text.Trim())
                cmd.Parameters.AddWithValue("@quantity", Convert.ToInt32(Guna2TextBox21.Text.Trim()))
                cmd.Parameters.AddWithValue("@expiration_date", Guna2DateTimePicker8.Value.ToString("yyyy-MM-dd"))
                cmd.Parameters.AddWithValue("@status", Guna2ComboBox7.Text.Trim())
                cmd.Parameters.AddWithValue("@id", Convert.ToInt32(Guna2TextBox25.Text.Trim()))

                cmd.ExecuteNonQuery()
            End Using

            ' 5. Refresh DataGridView
            Dim selectSql As String = "SELECT * FROM ads_on"
            Using cmd As New SQLiteCommand(selectSql, con)
                Using adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)
                    DataGridView11.DataSource = dt
                End Using
            End Using
        End Using

        ' 6. Show success message
        MessageBox.Show("Add Ons updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

        ' 7. Clear input fields
        Guna2TextBox21.Clear()
        Guna2TextBox22.Clear()
        Guna2TextBox23.Clear()
        Guna2TextBox24.Clear()
        Guna2TextBox25.Clear()
        Guna2ComboBox7.SelectedIndex = -1
    End Sub


    Private Sub Guna2Button37_Click(sender As Object, e As EventArgs) Handles Guna2Button37.Click
        ' 1. Check if ADS_ID is provided
        If String.IsNullOrWhiteSpace(Guna2TextBox25.Text) Then
            MessageBox.Show("Please select an ad to delete.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 2. Confirm deletion
        Dim result As DialogResult = MessageBox.Show("Are you sure you want to delete this aAdd Ons?", "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
        If result = DialogResult.No Then Exit Sub

        ' 3. Open SQLite connection
        Using con As New SQLiteConnection(connString)
            con.Open()

            ' 4. Delete the ad
            Dim deleteSql As String = "DELETE FROM ads_on WHERE ads_id=@id"
            Using cmd As New SQLiteCommand(deleteSql, con)
                cmd.Parameters.AddWithValue("@id", Convert.ToInt32(Guna2TextBox25.Text.Trim()))
                Dim rowsAffected As Integer = cmd.ExecuteNonQuery()

                If rowsAffected > 0 Then
                    MessageBox.Show("Add Ons deleted successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Else
                    MessageBox.Show("Add Ons found or already deleted.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End If
            End Using

            ' 5. Refresh DataGridView
            Dim selectSql As String = "SELECT * FROM ads_on"
            Using cmd As New SQLiteCommand(selectSql, con)
                Using adapter As New SQLiteDataAdapter(cmd)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)
                    DataGridView11.DataSource = dt
                End Using
            End Using
        End Using

        ' 6. Clear input fields including status combobox
        Guna2TextBox21.Clear()
        Guna2TextBox22.Clear()
        Guna2TextBox23.Clear()
        Guna2TextBox24.Clear()
        Guna2TextBox25.Clear()
        Guna2ComboBox7.SelectedIndex = -1
    End Sub

    Private Sub DataGridView11_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs) Handles DataGridView11.CellFormatting
        If DataGridView11.Columns(e.ColumnIndex).Name = "quantity" Then
            If e.Value IsNot Nothing AndAlso IsNumeric(e.Value) Then
                Dim qty As Integer = Convert.ToInt32(e.Value)

                If qty >= 50 Then
                    e.CellStyle.ForeColor = Color.Green
                ElseIf qty >= 1 And qty <= 49 Then
                    e.CellStyle.ForeColor = Color.Orange
                ElseIf qty = 0 Then
                    e.CellStyle.ForeColor = Color.Red
                End If
            End If
        End If
    End Sub

    Private Sub Label3_Click(sender As Object, e As EventArgs)
        Dim result = MessageBox.Show("Do you really want to logout?", "Confirm Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            LOGIN.Show()
            Close() ' Correct way to close the app
            CREATEACC.Hide()
            LOGIN.Guna2TextBox2.Text = ""
            LOGIN.Guna2TextBox1.Text = ""
        Else
            ' Do nothing (user cancelled)
        End If
    End Sub

    Private Sub Guna2Button39_Click(sender As Object, e As EventArgs) Handles Guna2Button39.Click
        Dim result As DialogResult = MessageBox.Show("Do you really want to logout?", "Confirm Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            LOGIN.Show()
            Me.Close() ' Correct way to close the app
            CREATEACC.Hide()
            LOGIN.Guna2TextBox2.Text = ""
            LOGIN.Guna2TextBox1.Text = ""
        Else
            ' Do nothing (user cancelled)
        End If
    End Sub

    Private Sub Guna2ContainerControl8_Click_1(sender As Object, e As EventArgs) Handles Guna2ContainerControl8.Click

    End Sub

    Private Sub Guna2DateTimePicker5_ValueChanged(sender As Object, e As EventArgs) Handles Guna2DateTimePicker5.ValueChanged

    End Sub

    Private Sub Panel1_Paint(sender As Object, e As PaintEventArgs) Handles Panel1.Paint

    End Sub
End Class


