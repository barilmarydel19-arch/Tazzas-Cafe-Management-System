Module TAZZAS
    Public TAZZAS As String = IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TAZZAS", "TAZZAS.db")
    Public connString As String = "Data Source=" & TAZZAS & ";Version=3;"
End Module
