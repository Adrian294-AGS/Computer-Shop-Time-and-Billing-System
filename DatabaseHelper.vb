Imports Microsoft.Data.Sqlite

Public Module DatabaseHelper
    Public ReadOnly Property DatabasePath As String
        Get
            Dim databaseFolder = IO.Path.Combine(AppContext.BaseDirectory, "Database")
            If Not IO.Directory.Exists(databaseFolder) Then IO.Directory.CreateDirectory(databaseFolder)
            Return IO.Path.Combine(databaseFolder, "computer_shop.db")
        End Get
    End Property

    Public Function CreateConnection() As SqliteConnection
        Return New SqliteConnection($"Data Source={DatabasePath}")
    End Function

    Public Sub InitializeDatabase()
        Using connection = CreateConnection()
            connection.Open()
            Dim transaction = connection.BeginTransaction()
            Try
                Execute(connection, transaction, "
                    CREATE TABLE IF NOT EXISTS stations (
                        station_id INTEGER PRIMARY KEY AUTOINCREMENT,
                        station_number TEXT NOT NULL UNIQUE,
                        status TEXT NOT NULL DEFAULT 'Available',
                        notes TEXT
                    );")
                Execute(connection, transaction, "
                    CREATE TABLE IF NOT EXISTS rates (
                        rate_id INTEGER PRIMARY KEY,
                        hourly_rate REAL NOT NULL,
                        per_minute_rate REAL NOT NULL
                    );")
                Execute(connection, transaction, "
                    CREATE TABLE IF NOT EXISTS sessions (
                        session_id INTEGER PRIMARY KEY AUTOINCREMENT,
                        station_id INTEGER NOT NULL,
                        customer_name TEXT,
                        time_in TEXT NOT NULL,
                        time_out TEXT,
                        duration_minutes INTEGER NOT NULL DEFAULT 0,
                        charge REAL NOT NULL DEFAULT 0,
                        session_status TEXT NOT NULL DEFAULT 'Active',
                        payment_status TEXT NOT NULl DEFAULT 'Unpaid',
                        FOREIGN KEY(station_id) REFERENCES stations(station_id)
                    );")

                Execute(connection, transaction,
                        "INSERT INTO stations (station_number, status) SELECT 'PC-01','Available' WHERE NOT EXISTS (SELECT 1 FROM stations);")
                For index = 2 To 8
                    Execute(connection, transaction,
                        $"INSERT INTO stations (station_number, status) SELECT 'PC-{index:D2}','Available' WHERE NOT EXISTS (SELECT 1 FROM stations WHERE station_number='PC-{index:D2}');")
                Next
                Execute(connection, transaction,
                        "INSERT INTO rates(rate_id, hourly_rate, per_minute_rate) SELECT 1,60,1 WHERE NOT EXISTS (SELECT 1 FROM rates WHERE rate_id=1);")
                transaction.Commit()
            Catch
                transaction.Rollback()
                Throw
            End Try
        End Using
    End Sub

    Private Sub Execute(connection As SqliteConnection, transaction As SqliteTransaction, sql As String)
        Using command = connection.CreateCommand()
            command.Transaction = transaction
            command.CommandText = sql
            command.ExecuteNonQuery()
        End Using
    End Sub

    Public Function GetPerMinuteRate() As Decimal
        Using connection = CreateConnection()
            connection.Open()
            Using command = connection.CreateCommand()
                command.CommandText = "SELECT per_minute_rate FROM rates WHERE rate_id=1;"
                Dim value = command.ExecuteScalar()
                If value Is Nothing Then Return 1D
                Return Convert.ToDecimal(value)
            End Using
        End Using
    End Function

    Public Function IsStationInUse(stationId As Integer) As Boolean
        Using connection = CreateConnection()
            connection.Open()
            Using command = connection.CreateCommand()
                command.CommandText = "SELECT COUNT(*) FROM sessions WHERE station_id=@id AND session_status='Active';"
                command.Parameters.AddWithValue("@id", stationId)
                Return Convert.ToInt32(command.ExecuteScalar()) > 0
            End Using
        End Using
    End Function

    Public Sub UpdateStationStatus(stationId As Integer)
        Using connection = CreateConnection()
            connection.Open()
            Using command = connection.CreateCommand()
                command.CommandText = "
                    UPDATE stations SET status =
                    CASE WHEN EXISTS (SELECT 1 FROM sessions WHERE station_id=@id AND session_status='Active')
                    THEN 'In Use' ELSE 'Available' END
                    WHERE station_id=@id;"
                command.Parameters.AddWithValue("@id", stationId)
                command.ExecuteNonQuery()
            End Using
        End Using
    End Sub
End Module
