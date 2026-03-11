Imports System.IO
Imports System.Windows.Forms
Module backup
    ' Times to perform backup (HH:mm)
    Private backupTimes As New List(Of String) From {"08:00", "13:00"}

    ' Track which backups have already run today
    Private backupDoneToday As New HashSet(Of String)

    ' Timer for checking backup schedule
    Private backupTimer As System.Windows.Forms.Timer

    ''' <summary>
    ''' Call this from your main form to start the automatic backup timer
    ''' </summary>
    Public Sub StartBackupTimer()
        backupTimer = New System.Windows.Forms.Timer()
        backupTimer.Interval = 60000 ' check every 60 seconds
        AddHandler backupTimer.Tick, AddressOf BackupTimer_Tick
        backupTimer.Start()
    End Sub

    ''' <summary>
    ''' Timer tick event checks if it's time to backup
    ''' </summary>
    Private Sub BackupTimer_Tick(sender As Object, e As EventArgs)
        Dim nowTime As String = DateTime.Now.ToString("HH:mm")

        ' Perform backup if the time matches and not already done
        If backupTimes.Contains(nowTime) AndAlso Not backupDoneToday.Contains(nowTime) Then
            backupDoneToday.Add(nowTime)
            AutomaticBackupTAZZAS()
        End If

        ' Reset backupDoneToday at midnight
        If DateTime.Now.Hour = 0 AndAlso DateTime.Now.Minute = 0 Then
            backupDoneToday.Clear()
        End If
    End Sub

    ''' <summary>
    ''' Performs the actual backup of TAZZAS.db with timestamped filename
    ''' </summary>
    Public Sub AutomaticBackupTAZZAS()
        Try
            Dim dbPath As String = Path.Combine(Application.StartupPath, "TAZZAS.db")
            Dim backupFolder As String = "C:\Users\PC\source\repos\TAZZAS1.0\TAZZAS DATABASE"

            ' Ensure original database exists
            If Not File.Exists(dbPath) Then
                MessageBox.Show("Database file not found: " & dbPath, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            ' Ensure backup folder exists
            If Not Directory.Exists(backupFolder) Then
                Directory.CreateDirectory(backupFolder)
            End If

            ' Create timestamped backup file
            Dim timestamp As String = DateTime.Now.ToString("yyyyMMdd_HHmmss")
            Dim backupFile As String = Path.Combine(backupFolder, $"TAZZAS_Backup_{timestamp}.db")
            File.Copy(dbPath, backupFile, True)

            ' Optional: log or show a notification
            Console.WriteLine("Backup created at: " & backupFile)

        Catch ex As Exception
            MessageBox.Show("Error during automatic backup: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Module
