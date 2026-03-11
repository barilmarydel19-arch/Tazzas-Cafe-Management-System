Imports System.IO
Imports System.Windows.Forms

Module manuallybackup

    ' Live database location (Local AppData)
    Private ReadOnly LocalDbPath As String =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                     "TAZZAS", "TAZZAS.db")

    ' Backup folder (Roaming AppData)
    Private ReadOnly RoamingBackupFolder As String =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                     "TAZZAS")

    Public Sub ShowBackupRestoreDialog()

        ' Ensure folders exist
        If Not Directory.Exists(Path.GetDirectoryName(LocalDbPath)) Then
            Directory.CreateDirectory(Path.GetDirectoryName(LocalDbPath))
        End If

        If Not Directory.Exists(RoamingBackupFolder) Then
            Directory.CreateDirectory(RoamingBackupFolder)
        End If

        ' Dialog
        Dim dlg As New Form With {
            .Text = "Backup / Restore TAZZAS.db",
            .Size = New Size(500, 200),
            .FormBorderStyle = FormBorderStyle.FixedDialog,
            .StartPosition = FormStartPosition.CenterScreen,
            .MaximizeBox = False,
            .MinimizeBox = False
        }

        ' Label
        Dim lblMessage As New Label With {
            .Text = "Select a backup file to restore or create a backup:",
            .Location = New Point(10, 10),
            .AutoSize = True
        }
        dlg.Controls.Add(lblMessage)

        ' TextBox
        Dim txtBackupPath As New TextBox With {
            .Location = New Point(10, 35),
            .Width = 360
        }
        dlg.Controls.Add(txtBackupPath)

        ' Browse
        Dim btnBrowse As New Button With {
            .Text = "Browse...",
            .Location = New Point(380, 33)
        }
        AddHandler btnBrowse.Click, Sub()
                                        Using ofd As New OpenFileDialog()
                                            ofd.InitialDirectory = RoamingBackupFolder
                                            ofd.Filter = "Database Backup (*.db)|*.db"
                                            If ofd.ShowDialog() = DialogResult.OK Then
                                                txtBackupPath.Text = ofd.FileName
                                            End If
                                        End Using
                                    End Sub
        dlg.Controls.Add(btnBrowse)

        ' Restore
        Dim btnRestore As New Button With {
            .Text = "Restore",
            .Location = New Point(200, 80),
            .Enabled = False
        }
        AddHandler btnRestore.Click, Sub()
                                         Try
                                             If Not File.Exists(txtBackupPath.Text) Then
                                                 MessageBox.Show("Backup file not found.", "Error")
                                                 Return
                                             End If

                                             ' Safety backup
                                             If File.Exists(LocalDbPath) Then
                                                 Dim preRestore As String =
                                                     Path.Combine(RoamingBackupFolder,
                                                     $"TAZZAS_PreRestore_{DateTime.Now:yyyyMMdd_HHmmss}.db")
                                                 File.Copy(LocalDbPath, preRestore, True)
                                             End If

                                             File.Copy(txtBackupPath.Text, LocalDbPath, True)

                                             MessageBox.Show("Restore complete. App will restart.", "Success")
                                             Application.Restart()
                                             Environment.Exit(0)

                                         Catch ex As Exception
                                             MessageBox.Show("Restore failed: " & ex.Message)
                                         End Try
                                     End Sub
        dlg.Controls.Add(btnRestore)

        ' Backup
        Dim btnBackup As New Button With {
            .Text = "Backup Now",
            .Location = New Point(300, 80)
        }
        AddHandler btnBackup.Click, Sub()
                                        Try
                                            If Not File.Exists(LocalDbPath) Then
                                                MessageBox.Show("Database not found.", "Error")
                                                Return
                                            End If

                                            Dim backupFile As String =
                                                Path.Combine(RoamingBackupFolder,
                                                $"TAZZAS_Backup_{DateTime.Now:yyyyMMdd_HHmmss}.db")

                                            File.Copy(LocalDbPath, backupFile, True)

                                            MessageBox.Show("Backup saved to:" & vbCrLf & backupFile, "Success")

                                        Catch ex As Exception
                                            MessageBox.Show("Backup failed: " & ex.Message)
                                        End Try
                                    End Sub
        dlg.Controls.Add(btnBackup)

        ' Cancel
        Dim btnCancel As New Button With {
            .Text = "Cancel",
            .Location = New Point(380, 80),
            .DialogResult = DialogResult.Cancel
        }
        dlg.Controls.Add(btnCancel)

        AddHandler txtBackupPath.TextChanged, Sub()
                                                  btnRestore.Enabled =
                                                      Not String.IsNullOrWhiteSpace(txtBackupPath.Text)
                                              End Sub

        dlg.ShowDialog()
    End Sub

End Module
