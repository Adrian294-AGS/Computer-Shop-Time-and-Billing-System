Public Class ComputerSession
    Public Property SessionId As Integer
    Public Property StationId As Integer
    Public Property StationNumber As String
    Public Property CustomerName As String
    Public Property TimeIn As Date
    Public Property TimeOut As Date?
    Public Property DurationMinutes As Integer
    Public Property Charge As Decimal
    Public Property SessionStatus As String
    Public Property PaymentStatus As String

    Public Sub New()
    End Sub

    Public Sub New(sessionId As Integer, stationId As Integer, customerName As String,
                   timeIn As Date, timeOut As Date?, stationNumber As String)
        Me.SessionId = sessionId
        Me.StationId = stationId
        Me.CustomerName = customerName
        Me.TimeIn = timeIn
        Me.TimeOut = timeOut
        Me.StationNumber = stationNumber
        Me.SessionStatus = If(timeOut.HasValue, "Completed", "Active")
    End Sub

    Public Function GetDurationMinutes(endTime As Date) As Integer
        If endTime < TimeIn Then
            Throw New ArgumentException("Time-out cannot be earlier than time-in.")
        End If
        Dim elapsed = endTime - TimeIn
        Return Math.Max(1, CInt(Math.Ceiling(elapsed.TotalMinutes)))
    End Function

    Public Function CalculateCharge(minutes As Integer, perMinuteRate As Decimal) As Decimal
        If minutes < 0 Then Throw New ArgumentOutOfRangeException(NameOf(minutes))
        If perMinuteRate < 0D Then Throw New ArgumentOutOfRangeException(NameOf(perMinuteRate))
        Return Math.Round(minutes * perMinuteRate, 2)
    End Function
End Class
