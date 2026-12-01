Imports Microsoft.Data.Sqlite

Public Class RateMaintenanceForm
    Inherits Form

    Private ReadOnly txtHourly As New TextBox With {.Width = 180}
    Private ReadOnly txtPerMinute As New TextBox With {.Width = 180}
    Private ReadOnly errorProvider As New ErrorProvider With {.BlinkStyle = ErrorBlinkStyle.NeverBlink}

    Public Sub New()
        Text = "Rate Maintenance"
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(420, 260)
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        InitializeLayout()
        LoadRate()
    End Sub

    Private Sub InitializeLayout()
        Font = New Font("Segoe UI", 10F)
        BackColor = Color.FromArgb(246, 249, 252)

        Dim title = New Label With {
            .Text = "Billing Rate Settings",
            .Font = New Font("Segoe UI", 16F, FontStyle.Bold),
            .ForeColor = Color.FromArgb(30, 64, 175),
            .Location = New Point(25, 20),
            .AutoSize = True
        }
        Controls.Add(title)

        Dim panel = New Panel With {
            .Location = New Point(25, 65),
            .Size = New Size(370, 130),
            .BackColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle
        }
        panel.Controls.Add(New Label With {.Text = "Hourly rate:", .Location = New Point(20, 24), .AutoSize = True})
        txtHourly.Location = New Point(170, 20)
        panel.Controls.Add(txtHourly)
        panel.Controls.Add(New Label With {.Text = "Per-minute rate:", .Location = New Point(20, 68), .AutoSize = True})
        txtPerMinute.Location = New Point(170, 64)
        panel.Controls.Add(txtPerMinute)
        Controls.Add(panel)

        Dim saveButton = New Button With {
            .Text = "Save Rate",
            .Location = New Point(245, 210),
            .Size = New Size(150, 36),
            .BackColor = Color.FromArgb(37, 99, 235),
            .ForeColor = Color.White,
            .FlatStyle = FlatStyle.Flat
        }
        AddHandler saveButton.Click, AddressOf SaveRate
        Controls.Add(saveButton)
    End Sub

    Private Sub LoadRate()
        Try
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "SELECT hourly_rate, per_minute_rate FROM rates WHERE rate_id=1;"
                    Using reader = command.ExecuteReader()
                        If reader.Read() Then
                            txtHourly.Text = Convert.ToDecimal(reader("hourly_rate")).ToString("0.00")
                            txtPerMinute.Text = Convert.ToDecimal(reader("per_minute_rate")).ToString("0.00")
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            ShowDatabaseError(ex)
        End Try
    End Sub

    Private Sub SaveRate(sender As Object, e As EventArgs)
        errorProvider.Clear()
        Dim hourly, minute As Decimal
        If Not Decimal.TryParse(txtHourly.Text, hourly) OrElse hourly < 0D Then
            errorProvider.SetError(txtHourly, "Enter a valid non-negative hourly rate.")
            txtHourly.Focus()
            Return
        End If
        If Not Decimal.TryParse(txtPerMinute.Text, minute) OrElse minute < 0D Then
            errorProvider.SetError(txtPerMinute, "Enter a valid non-negative per-minute rate.")
            txtPerMinute.Focus()
            Return
        End If
        Try
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "UPDATE rates SET hourly_rate=@hourly, per_minute_rate=@minute WHERE rate_id=1;"
                    command.Parameters.AddWithValue("@hourly", hourly)
                    command.Parameters.AddWithValue("@minute", minute)
                    command.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Billing rate saved.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            DialogResult = DialogResult.OK
        Catch ex As Exception
            ShowDatabaseError(ex)
        End Try
    End Sub

    Private Sub ShowDatabaseError(ex As Exception)
        MessageBox.Show("Database operation failed: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub
End Class
