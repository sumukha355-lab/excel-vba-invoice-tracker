Attribute VB_Name = "InvoiceStatus"
Option Explicit

Private Function CalculateStatus( _
    ByVal amount As Double, _
    ByVal paid As Double, _
    ByVal dueDateText As String) As String

    If amount <= 0 Then

        CalculateStatus = "Outstanding"
        Exit Function

    End If

    If paid >= amount Then

        CalculateStatus = "Paid"
        Exit Function

    End If

    If paid > 0 And paid < amount Then

        CalculateStatus = "Partially Paid"
        Exit Function

    End If

    If IsDate(dueDateText) Then

        If CDate(dueDateText) < Date Then
            CalculateStatus = "Overdue"
        Else
            CalculateStatus = "Outstanding"
        End If

    Else

        CalculateStatus = "Outstanding"

    End If

End Function

Public Sub CheckSample()
    Debug.Assert CalculateStatus(1000, 1000, "") = "Paid"
    Debug.Assert CalculateStatus(1000, 400, CStr(Date - 5)) = "Partially Paid"
    Debug.Assert CalculateStatus(1000, 0, CStr(Date - 5)) = "Overdue"
    Debug.Assert CalculateStatus(1000, 0, CStr(Date + 5)) = "Outstanding"
    Debug.Print "Four invoice status checks completed."
End Sub
