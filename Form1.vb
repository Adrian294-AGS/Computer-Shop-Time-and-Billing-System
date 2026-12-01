Imports Microsoft.Data.Sqlite
Imports System.Data
Imports System.Drawing.Printing
Imports System.IO

Public Class Form1
    Private ReadOnly stationGrid As New DataGridView
    Private ReadOnly sessionGrid As New DataGridView
    Private ReadOnly cmbStations As New ComboBox
    Private ReadOnly txtCustomer As New TextBox
    Private ReadOnly txtSearch As New TextBox
    Private ReadOnly cmbStatus As New ComboBox
    Private ReadOnly cmbStationFilter As New ComboBox
    Private ReadOnly dtpDate As New DateTimePicker
    Private ReadOnly chkDate As New CheckBox
    Private ReadOnly lblActive As New Label
    Private ReadOnly lblCompleted As New Label
    Private ReadOnly lblUnpaid As New Label
    Private ReadOnly errorProvider As New ErrorProvider With {.BlinkStyle = ErrorBlinkStyle.NeverBlink}
    Private ReadOnly statusStrip As New StatusStrip
    Private ReadOnly statusLabel As New ToolStripStatusLabel("Ready")
    Private ReadOnly printDocument As New PrintDocument
    Private printReceipt As Boolean
    Private receiptLines As New List(Of String)

    Public Sub New()
        InitializeComponent()
        ConfigureMenu()
        ConfigureLayout()
        AddHandler Load, AddressOf Form1_Load
        AddHandler printDocument.PrintPage, AddressOf PrintDocument_PrintPage
    End Sub

    Private Sub Form1_Load(sender As Object, e As EventArgs)
        Try
            DatabaseHelper.InitializeDatabase()
            LoadStations()
            LoadSessions()
            SetStatus("Database ready.")
        Catch ex As Exception
            ShowError("Unable to initialize the database.", ex)
        End Try
    End Sub

    Private Sub ConfigureMenu()
        Dim menu As New MenuStrip
        Dim fileMenu = New ToolStripMenuItem("&File")
        fileMenu.DropDownItems.Add("Export sessions to CSV", Nothing, AddressOf ExportCsv)
        fileMenu.DropDownItems.Add("Save dashboard screenshot", Nothing, AddressOf SaveDashboardScreenshot)
        fileMenu.DropDownItems.Add(New ToolStripSeparator)
        fileMenu.DropDownItems.Add("Exit", Nothing, Sub() Close())

        Dim stationMenu = New ToolStripMenuItem("&Stations")
        stationMenu.DropDownItems.Add("Manage billing rates", Nothing, AddressOf OpenRateForm)

        Dim reportMenu = New ToolStripMenuItem("&Reports")
        reportMenu.DropDownItems.Add("Daily usage report", Nothing, AddressOf PrintDailyReport)

        menu.Items.Add(fileMenu)
        menu.Items.Add(stationMenu)
        menu.Items.Add(reportMenu)
        MainMenuStrip = menu
        Controls.Add(menu)
    End Sub

    Private Sub ConfigureLayout()
        Dim header = New Panel With {
            .Location = New Point(0, 24),
            .Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right,
            .Width = ClientSize.Width,
            .Height = 88,
            .BackColor = Color.FromArgb(30, 64, 175)
        }
        Dim title = New Label With {
            .Text = "Computer Shop Billing",
            .Font = New Font("Segoe UI", 20F, FontStyle.Bold),
            .ForeColor = Color.White,
            .Location = New Point(24, 20),
            .AutoSize = True
        }
        Dim subtitle = New Label With {
            .Text = "Session monitoring and point-of-sale",
            .ForeColor = Color.FromArgb(219, 234, 254),
            .Location = New Point(26, 53),
            .AutoSize = True
        }
        header.Controls.Add(title)
        header.Controls.Add(subtitle)
        Controls.Add(header)

        Dim left = New Panel With {
            .Location = New Point(0, 112),
            .Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left,
            .Width = 260,
            .Height = ClientSize.Height - 136,
            .Padding = New Padding(12),
            .BackColor = Color.White
        }
        Dim leftTitle = New Label With {.Text = "Start a Session", .Font = New Font("Segoe UI", 14F, FontStyle.Bold),
                                         .ForeColor = Color.FromArgb(30, 64, 175), .Location = New Point(18, 12), .AutoSize = True}
        left.Controls.Add(leftTitle)
        left.Controls.Add(New Label With {.Text = "Computer station", .Location = New Point(18, 58), .AutoSize = True})
        cmbStations.Location = New Point(18, 82)
        cmbStations.Size = New Size(210, 28)
        cmbStations.DropDownStyle = ComboBoxStyle.DropDownList
        left.Controls.Add(cmbStations)
        left.Controls.Add(New Label With {.Text = "Customer name (optional)", .Location = New Point(18, 124), .AutoSize = True})
        txtCustomer.Location = New Point(18, 148)
        txtCustomer.Size = New Size(210, 30)
        left.Controls.Add(txtCustomer)

        Dim startButton = CreateActionButton("Start Session", 18, 194, Color.FromArgb(37, 99, 235))
        AddHandler startButton.Click, AddressOf StartSession
        left.Controls.Add(startButton)
        Dim endButton = CreateActionButton("End Selected Session", 18, 238, Color.FromArgb(5, 150, 105))
        AddHandler endButton.Click, AddressOf EndSelectedSession
        left.Controls.Add(endButton)
        Dim paidButton = CreateActionButton("Mark as Paid", 18, 282, Color.FromArgb(14, 116, 144))
        AddHandler paidButton.Click, AddressOf MarkPaid
        left.Controls.Add(paidButton)
        Dim receiptButton = CreateActionButton("Print Receipt", 18, 326, Color.FromArgb(71, 85, 105))
        AddHandler receiptButton.Click, AddressOf PrintSelectedReceipt
        left.Controls.Add(receiptButton)
        Dim deleteButton = CreateActionButton("Delete Session", 18, 370, Color.FromArgb(220, 38, 38))
        AddHandler deleteButton.Click, AddressOf DeleteSelectedSession
        left.Controls.Add(deleteButton)
        Controls.Add(left)

        Dim center = New Panel With {
            .Location = New Point(260, 112),
            .Size = New Size(ClientSize.Width - 260, ClientSize.Height - 136),
            .Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right,
            .Padding = New Padding(12)
        }
        center.Controls.Add(CreateMetricPanel(lblActive, "ACTIVE", 12))
        center.Controls.Add(CreateMetricPanel(lblCompleted, "COMPLETED", 220))
        center.Controls.Add(CreateMetricPanel(lblUnpaid, "UNPAID", 428))

        Dim filterPanel = New Panel With {
            .Location = New Point(12, 116),
            .Size = New Size(870, 96),
            .Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right,
            .BackColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle
        }
        filterPanel.Controls.Add(New Label With {.Text = "Search", .Location = New Point(12, 14), .AutoSize = True})
        txtSearch.Location = New Point(12, 38)
        txtSearch.Size = New Size(220, 28)
        filterPanel.Controls.Add(txtSearch)

        filterPanel.Controls.Add(New Label With {.Text = "Status", .Location = New Point(250, 14), .AutoSize = True})
        cmbStatus.Location = New Point(250, 38)
        cmbStatus.Size = New Size(130, 28)
        cmbStatus.DropDownStyle = ComboBoxStyle.DropDownList
        cmbStatus.Items.AddRange({"All", "Active", "Completed"})
        cmbStatus.SelectedIndex = 0
        filterPanel.Controls.Add(cmbStatus)

        filterPanel.Controls.Add(New Label With {.Text = "Station", .Location = New Point(398, 14), .AutoSize = True})
        cmbStationFilter.Location = New Point(398, 38)
        cmbStationFilter.Size = New Size(130, 28)
        cmbStationFilter.DropDownStyle = ComboBoxStyle.DropDownList
        filterPanel.Controls.Add(cmbStationFilter)

        chkDate.Text = "Date"
        chkDate.Location = New Point(546, 15)
        chkDate.AutoSize = True
        filterPanel.Controls.Add(chkDate)
        dtpDate.Location = New Point(546, 38)
        dtpDate.Size = New Size(150, 28)
        dtpDate.Format = DateTimePickerFormat.Short
        filterPanel.Controls.Add(dtpDate)

        Dim searchButton = New Button With {
            .Text = "Apply",
            .Location = New Point(715, 36),
            .Size = New Size(125, 30),
            .FlatStyle = FlatStyle.Flat,
            .BackColor = Color.FromArgb(37, 99, 235),
            .ForeColor = Color.White
        }
        AddHandler searchButton.Click, AddressOf LoadSessions
        filterPanel.Controls.Add(searchButton)
        center.Controls.Add(filterPanel)

        ConfigureGrid(sessionGrid)
        sessionGrid.Location = New Point(12, 224)
        sessionGrid.Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right
        sessionGrid.Size = New Size(870, 315)
        center.Controls.Add(sessionGrid)
        Controls.Add(center)

        statusLabel.Spring = True
        statusStrip.Items.Add(statusLabel)
        statusStrip.Dock = DockStyle.Bottom
        Controls.Add(statusStrip)
        BringToFront()
    End Sub

    Private Function CreateMetricPanel(label As Label, caption As String, x As Integer) As Panel
        label.Font = New Font("Segoe UI", 18F, FontStyle.Bold)
        label.ForeColor = Color.FromArgb(30, 64, 175)
        label.Location = New Point(16, 12)
        label.AutoSize = True
        label.Text = "0"
        Dim panel = New Panel With {
            .Location = New Point(x, 12),
            .Size = New Size(196, 92),
            .BackColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle
        }
        panel.Controls.Add(label)
        panel.Controls.Add(New Label With {.Text = caption, .Location = New Point(16, 55), .AutoSize = True,
                                           .ForeColor = Color.FromArgb(100, 116, 139)})
        Return panel
    End Function

    Private Function CreateActionButton(text As String, x As Integer, y As Integer, color As Color) As Button
        Return New Button With {
            .Text = text,
            .Location = New Point(x, y),
            .Size = New Size(210, 36),
            .FlatStyle = FlatStyle.Flat,
            .BackColor = color,
            .ForeColor = Color.White
        }
    End Function

    Private Sub ConfigureGrid(grid As DataGridView)
        grid.AllowUserToAddRows = False
        grid.AllowUserToDeleteRows = False
        grid.ReadOnly = True
        grid.MultiSelect = False
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        grid.RowHeadersVisible = False
        grid.BackgroundColor = Color.White
        grid.BorderStyle = BorderStyle.None
        grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252)
        grid.EnableHeadersVisualStyles = False
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 64, 175)
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        grid.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 9F, FontStyle.Bold)
        grid.ColumnHeadersHeight = 38
    End Sub

    Private Sub LoadStations()
        cmbStations.Items.Clear()
        cmbStationFilter.Items.Clear()
        cmbStationFilter.Items.Add("All")
        Using connection = DatabaseHelper.CreateConnection()
            connection.Open()
            Using command = connection.CreateCommand()
                command.CommandText = "SELECT station_id, station_number, status FROM stations ORDER BY station_number;"
                Using reader = command.ExecuteReader()
                    While reader.Read()
                        Dim stationId = Convert.ToInt32(reader("station_id"))
                        Dim text = $"{reader("station_number")} - {reader("status")}"
                        cmbStations.Items.Add(New StationItem(stationId, text))
                        cmbStationFilter.Items.Add(Convert.ToString(reader("station_number")))
                    End While
                End Using
            End Using
        End Using
        If cmbStations.Items.Count > 0 Then cmbStations.SelectedIndex = 0
        cmbStationFilter.SelectedIndex = 0
    End Sub

    Private Sub LoadSessions(Optional sender As Object = Nothing, Optional e As EventArgs = Nothing)
        Try
            Dim table As New DataTable
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Dim sql = "SELECT s.session_id AS ID, st.station_number AS Station,
                           s.customer_name AS Customer, s.time_in AS [Time In], s.time_out AS [Time Out],
                           s.duration_minutes AS Minutes, s.charge AS Charge,
                           s.session_status AS Status, s.payment_status AS Payment,
                           s.station_id
                           FROM sessions s JOIN stations st ON st.station_id=s.station_id WHERE 1=1"
                If txtSearch.Text.Trim().Length > 0 Then
                    sql &= " AND (st.station_number LIKE @search OR s.customer_name LIKE @search)"
                End If
                If cmbStatus.SelectedIndex > 0 Then sql &= " AND s.session_status=@status"
                If cmbStationFilter.SelectedIndex > 0 Then sql &= " AND st.station_number=@station"
                If chkDate.Checked Then sql &= " AND date(s.time_in)=date(@date)"
                sql &= " ORDER BY s.session_id DESC;"
                Using command = connection.CreateCommand()
                    command.CommandText = sql
                    command.Parameters.AddWithValue("@search", "%" & txtSearch.Text.Trim() & "%")
                    command.Parameters.AddWithValue("@status", cmbStatus.Text)
                    command.Parameters.AddWithValue("@station", cmbStationFilter.Text)
                    command.Parameters.AddWithValue("@date", dtpDate.Value.ToString("yyyy-MM-dd"))
                    table.Columns.Add("ID", GetType(Integer))
                    table.Columns.Add("Station", GetType(String))
                    table.Columns.Add("Customer", GetType(String))
                    table.Columns.Add("Time In", GetType(String))
                    table.Columns.Add("Time Out", GetType(String))
                    table.Columns.Add("Minutes", GetType(Integer))
                    table.Columns.Add("Charge", GetType(Decimal))
                    table.Columns.Add("Status", GetType(String))
                    table.Columns.Add("Payment", GetType(String))
                    table.Columns.Add("station_id", GetType(Integer))
                    Using reader = command.ExecuteReader()
                        While reader.Read()
                            table.Rows.Add(
                                Convert.ToInt32(reader("ID")),
                                Convert.ToString(reader("Station")),
                                If(Convert.ToString(reader("Customer")), ""),
                                Convert.ToString(reader("Time In")),
                                If(Convert.ToString(reader("Time Out")), ""),
                                Convert.ToInt32(reader("Minutes")),
                                Convert.ToDecimal(reader("Charge")),
                                Convert.ToString(reader("Status")),
                                Convert.ToString(reader("Payment")),
                                Convert.ToInt32(reader("station_id")))
                        End While
                    End Using
                End Using
            End Using
            sessionGrid.DataSource = table
            If sessionGrid.Columns.Contains("station_id") Then sessionGrid.Columns("station_id").Visible = False
            If sessionGrid.Columns.Contains("Charge") Then
                sessionGrid.Columns("Charge").DefaultCellStyle.Format = "N2"
                sessionGrid.Columns("Charge").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            End If
            UpdateMetrics()
            SetStatus($"{table.Rows.Count} session record(s) displayed.")
        Catch ex As Exception
            ShowError("Unable to load sessions.", ex)
        End Try
    End Sub

    Private Sub UpdateMetrics()
        Using connection = DatabaseHelper.CreateConnection()
            connection.Open()
            Using command = connection.CreateCommand()
                command.CommandText = "
                    SELECT
                    (SELECT COUNT(*) FROM sessions WHERE session_status='Active'),
                    (SELECT COUNT(*) FROM sessions WHERE session_status='Completed'),
                    (SELECT COUNT(*) FROM sessions WHERE payment_status='Unpaid');"
                Using reader = command.ExecuteReader()
                    If reader.Read() Then
                        lblActive.Text = Convert.ToString(reader(0))
                        lblCompleted.Text = Convert.ToString(reader(1))
                        lblUnpaid.Text = Convert.ToString(reader(2))
                    End If
                End Using
            End Using
        End Using
    End Sub

    Private Sub StartSession(sender As Object, e As EventArgs)
        errorProvider.Clear()
        If cmbStations.SelectedItem Is Nothing Then
            errorProvider.SetError(cmbStations, "Select a station.")
            Return
        End If
        Dim station = CType(cmbStations.SelectedItem, StationItem)
        Try
            If DatabaseHelper.IsStationInUse(station.Id) Then
                MessageBox.Show("This station already has an active session.", "Station unavailable",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "
                        INSERT INTO sessions(station_id, customer_name, time_in, session_status, payment_status)
                        VALUES(@station, @customer, @timein, 'Active', 'Unpaid');"
                    command.Parameters.AddWithValue("@station", station.Id)
                    command.Parameters.AddWithValue("@customer",
                                                    If(txtCustomer.Text.Trim(), DBNull.Value.ToString()))
                    command.Parameters.AddWithValue("@timein", Date.Now.ToString("O"))
                    command.ExecuteNonQuery()
                End Using
            End Using
            DatabaseHelper.UpdateStationStatus(station.Id)
            txtCustomer.Clear()
            LoadStations()
            LoadSessions()
            SetStatus("Session started successfully.")
        Catch ex As Exception
            ShowError("Unable to start the session.", ex)
        End Try
    End Sub

    Private Sub EndSelectedSession(sender As Object, e As EventArgs)
        Dim sessionId = GetSelectedSessionId()
        If Not sessionId.HasValue Then
            MessageBox.Show("Select an active session.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Try
            Dim now = Date.Now
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Dim stationId As Integer
                Dim timeInText As String
                Using command = connection.CreateCommand()
                    command.CommandText = "SELECT station_id, time_in, session_status FROM sessions WHERE session_id=@id;"
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    Using reader = command.ExecuteReader()
                        If Not reader.Read() Then Return
                        If Convert.ToString(reader("session_status")) <> "Active" Then
                            MessageBox.Show("The selected session is already completed.", "Session status",
                                            MessageBoxButtons.OK, MessageBoxIcon.Information)
                            Return
                        End If
                        stationId = Convert.ToInt32(reader("station_id"))
                        timeInText = Convert.ToString(reader("time_in"))
                    End Using
                End Using

                Dim session = New ComputerSession(sessionId.Value, stationId, "", Date.Parse(timeInText), now, "")
                Dim minutes = session.GetDurationMinutes(now)
                Dim charge = session.CalculateCharge(minutes, DatabaseHelper.GetPerMinuteRate())
                Using command = connection.CreateCommand()
                    command.CommandText = "
                        UPDATE sessions SET time_out=@timeout, duration_minutes=@minutes, charge=@charge,
                        session_status='Completed' WHERE session_id=@id;"
                    command.Parameters.AddWithValue("@timeout", now.ToString("O"))
                    command.Parameters.AddWithValue("@minutes", minutes)
                    command.Parameters.AddWithValue("@charge", charge)
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    command.ExecuteNonQuery()
                End Using
                DatabaseHelper.UpdateStationStatus(stationId)
                MessageBox.Show($"Session ended.{Environment.NewLine}Duration: {minutes} minute(s){Environment.NewLine}Charge: {charge:N2}",
                                "Billing completed", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End Using
            LoadStations()
            LoadSessions()
            SetStatus("Session completed and station restored to Available.")
        Catch ex As ArgumentException
            MessageBox.Show(ex.Message, "Invalid time", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        Catch ex As Exception
            ShowError("Unable to end the session.", ex)
        End Try
    End Sub

    Private Sub MarkPaid(sender As Object, e As EventArgs)
        Dim sessionId = GetSelectedSessionId()
        If Not sessionId.HasValue Then
            MessageBox.Show("Select a session.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Try
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "UPDATE sessions SET payment_status='Paid' WHERE session_id=@id;"
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    command.ExecuteNonQuery()
                End Using
            End Using
            LoadSessions()
            SetStatus("Payment status updated.")
        Catch ex As Exception
            ShowError("Unable to update payment status.", ex)
        End Try
    End Sub

    Private Sub DeleteSelectedSession(sender As Object, e As EventArgs)
        Dim sessionId = GetSelectedSessionId()
        If Not sessionId.HasValue Then
            MessageBox.Show("Select a session.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        If MessageBox.Show("Delete the selected session? This cannot be undone.", "Confirm delete",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning) <> DialogResult.Yes Then Return
        Try
            Dim stationId As Integer
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "SELECT station_id FROM sessions WHERE session_id=@id;"
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    stationId = Convert.ToInt32(command.ExecuteScalar())
                End Using
                Using command = connection.CreateCommand()
                    command.CommandText = "DELETE FROM sessions WHERE session_id=@id;"
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    command.ExecuteNonQuery()
                End Using
                DatabaseHelper.UpdateStationStatus(stationId)
            End Using
            LoadStations()
            LoadSessions()
            SetStatus("Session deleted.")
        Catch ex As Exception
            ShowError("Unable to delete the session.", ex)
        End Try
    End Sub

    Private Function GetSelectedSessionId() As Integer?
        If sessionGrid.CurrentRow Is Nothing OrElse sessionGrid.CurrentRow.DataBoundItem Is Nothing Then Return Nothing
        Dim row = CType(sessionGrid.CurrentRow.DataBoundItem, DataRowView)
        Return Convert.ToInt32(row("ID"))
    End Function

    Private Sub OpenRateForm(sender As Object, e As EventArgs)
        Using form = New RateMaintenanceForm
            form.ShowDialog(Me)
        End Using
    End Sub

    Private Sub ExportCsv(sender As Object, e As EventArgs)
        If sessionGrid.Rows.Count = 0 Then
            MessageBox.Show("There are no sessions to export.", "Export", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Using dialog = New SaveFileDialog With {.Filter = "CSV files (*.csv)|*.csv",
                                                .FileName = "sessions_" & Date.Now.ToString("yyyyMMdd") & ".csv"}
            If dialog.ShowDialog(Me) <> DialogResult.OK Then Return
            Try
                Using writer = New StreamWriter(dialog.FileName)
                    Dim headers = sessionGrid.Columns.Cast(Of DataGridViewColumn).
                                      Where(Function(c) c.Visible).Select(Function(c) c.HeaderText)
                    writer.WriteLine(String.Join(",", headers.Select(Function(h) """" & h.Replace("""", """""") & """")))
                    For Each row As DataGridViewRow In sessionGrid.Rows
                        Dim values = sessionGrid.Columns.Cast(Of DataGridViewColumn).
                                      Where(Function(c) c.Visible).
                                      Select(Function(c) """" & Convert.ToString(row.Cells(c.Index).Value).Replace("""", """""") & """")
                        writer.WriteLine(String.Join(",", values))
                    Next
                End Using
                SetStatus("CSV export completed.")
                MessageBox.Show("Session data exported successfully.", "Export",
                                MessageBoxButtons.OK, MessageBoxIcon.Information)
            Catch ex As Exception
                ShowError("Unable to export the CSV file.", ex)
            End Try
        End Using
    End Sub

    Private Sub SaveDashboardScreenshot(sender As Object, e As EventArgs)
        Try
            Dim evidenceFolder = Path.GetFullPath(Path.Combine(
                AppContext.BaseDirectory, "..", "..", "..", "..", "04_Evidence"))
            Directory.CreateDirectory(evidenceFolder)
            Dim fileName = "01_Main_Dashboard_" & Date.Now.ToString("yyyyMMdd_HHmmss") & ".png"
            Dim filePath = Path.Combine(evidenceFolder, fileName)
            Using image = New Bitmap(Width, Height)
                DrawToBitmap(image, New Rectangle(0, 0, Width, Height))
                image.Save(filePath, Imaging.ImageFormat.Png)
            End Using
            SetStatus("Dashboard screenshot saved to 04_Evidence.")
            MessageBox.Show("Dashboard screenshot saved:" & Environment.NewLine & filePath,
                            "Evidence saved", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            ShowError("Unable to save the dashboard screenshot.", ex)
        End Try
    End Sub

    Private Sub PrintSelectedReceipt(sender As Object, e As EventArgs)
        Dim sessionId = GetSelectedSessionId()
        If Not sessionId.HasValue Then
            MessageBox.Show("Select a session.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        receiptLines.Clear()
        Try
            Using connection = DatabaseHelper.CreateConnection()
                connection.Open()
                Using command = connection.CreateCommand()
                    command.CommandText = "
                        SELECT st.station_number, s.customer_name, s.time_in, s.time_out,
                               s.duration_minutes, s.charge, s.session_status, s.payment_status
                        FROM sessions s JOIN stations st ON st.station_id=s.station_id
                        WHERE s.session_id=@id;"
                    command.Parameters.AddWithValue("@id", sessionId.Value)
                    Using reader = command.ExecuteReader()
                        If reader.Read() Then
                            receiptLines.Add("COMPUTER SHOP BILLING RECEIPT")
                            receiptLines.Add("--------------------------------")
                            receiptLines.Add("Receipt ID: " & sessionId.Value.ToString("D6"))
                            receiptLines.Add("Date: " & Date.Now.ToString("MMM dd, yyyy hh:mm tt"))
                            receiptLines.Add("Station: " & Convert.ToString(reader("station_number")))
                            receiptLines.Add("Customer: " & If(Convert.ToString(reader("customer_name")), "Walk-in"))
                            receiptLines.Add("Time In: " & Convert.ToString(reader("time_in")))
                            receiptLines.Add("Time Out: " & If(Convert.ToString(reader("time_out")), "Not ended"))
                            receiptLines.Add("Duration: " & Convert.ToString(reader("duration_minutes")) & " minute(s)")
                            receiptLines.Add("Session: " & Convert.ToString(reader("session_status")))
                            receiptLines.Add("Payment: " & Convert.ToString(reader("payment_status")))
                            receiptLines.Add("--------------------------------")
                            receiptLines.Add("TOTAL CHARGE: " & Convert.ToDecimal(reader("charge")).ToString("N2"))
                        End If
                    End Using
                End Using
            End Using
            If receiptLines.Count = 0 Then Return
            printReceipt = True
            ShowPrintPreview()
        Catch ex As Exception
            ShowError("Unable to prepare the receipt.", ex)
        End Try
    End Sub

    Private Sub PrintDailyReport(sender As Object, e As EventArgs)
        receiptLines.Clear()
        receiptLines.Add("COMPUTER SHOP DAILY USAGE REPORT")
        receiptLines.Add("Date: " & Date.Now.ToString("MMMM dd, yyyy"))
        receiptLines.Add("--------------------------------")
        Using connection = DatabaseHelper.CreateConnection()
            connection.Open()
            Dim totalSessions As Integer
            Dim totalMinutes As Integer
            Dim totalCharge As Decimal
            Using command = connection.CreateCommand()
                command.CommandText = "
                    SELECT COUNT(*), COALESCE(SUM(duration_minutes),0),
                           COALESCE(SUM(charge),0)
                    FROM sessions WHERE date(time_in)=date('now');"
                Using reader = command.ExecuteReader()
                    If reader.Read() Then
                        totalSessions = Convert.ToInt32(reader(0))
                        totalMinutes = Convert.ToInt32(reader(1))
                        totalCharge = Convert.ToDecimal(reader(2))
                    End If
                End Using
            End Using
            receiptLines.Add($"Total Sessions: {totalSessions}")
            receiptLines.Add($"Total Usage: {totalMinutes} minute(s)")
            receiptLines.Add($"Total Billing: {totalCharge:N2}")
            receiptLines.Add("")
            receiptLines.Add("Station  Customer       Status      Payment")
            receiptLines.Add("--------------------------------")
            Using command = connection.CreateCommand()
                command.CommandText = "
                    SELECT st.station_number, s.customer_name, s.session_status, s.payment_status
                    FROM sessions s JOIN stations st ON st.station_id=s.station_id
                    WHERE date(s.time_in)=date('now') ORDER BY s.session_id;"
                Using reader = command.ExecuteReader()
                    While reader.Read()
                        receiptLines.Add($"{reader("station_number"),-8} {If(Convert.ToString(reader("customer_name")), "Walk-in"),-15} " &
                                         $"{reader("session_status"),-11} {reader("payment_status")}")
                    End While
                End Using
            End Using
        End Using
        printReceipt = False
        ShowPrintPreview()
    End Sub

    Private Sub ShowPrintPreview()
        Try
            Using preview = New PrintPreviewDialog
                preview.Document = printDocument
                preview.Width = 900
                preview.Height = 700
                preview.StartPosition = FormStartPosition.CenterParent
                preview.ShowDialog(Me)
            End Using
        Catch ex As Exception
            ShowError("Unable to open print preview.", ex)
        End Try
    End Sub

    Private Sub PrintDocument_PrintPage(sender As Object, e As PrintPageEventArgs)
        Dim y As Integer = 60
        Dim font = New Font("Courier New", 11F)
        For Each line In receiptLines
            e.Graphics.DrawString(line, If(line.Contains("TOTAL"), New Font("Courier New", 12F, FontStyle.Bold), font),
                                  Brushes.Black, 70, y)
            y += 24
        Next
    End Sub

    Private Sub SetStatus(message As String)
        statusLabel.Text = message
    End Sub

    Private Sub ShowError(context As String, ex As Exception)
        SetStatus("Operation failed.")
        MessageBox.Show(context & Environment.NewLine & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub

    Private Class StationItem
        Public Sub New(id As Integer, text As String)
            Me.Id = id
            Me.Text = text
        End Sub
        Public ReadOnly Property Id As Integer
        Public ReadOnly Property Text As String
        Public Overrides Function ToString() As String
            Return Text
        End Function
    End Class
End Class
