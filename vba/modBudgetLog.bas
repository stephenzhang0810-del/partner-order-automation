Attribute VB_Name = "modBudgetLog"
Option Explicit

' After an order is sent, logs its clean lines to the Budget_Tracker
' so spend against the sampling budget stays current, then clears the
' order lines so the next order starts fresh.

Public Sub LogOrderToBudget()
    Dim wsO As Worksheet, wsB As Worksheet
    Dim r As Long, nextRow As Long, added As Long

    Set wsO = ThisWorkbook.Worksheets("Partner_Order")
    Set wsB = ThisWorkbook.Worksheets("Budget_Tracker")

    If CStr(ThisWorkbook.Names("OrderStatus").RefersToRange.Value) <> "READY TO SEND" Then
        MsgBox "Only orders that passed every check can be logged.", vbExclamation
        Exit Sub
    End If

    If MsgBox("Log this order to the budget and clear the order lines?", _
              vbYesNo + vbQuestion, "Log order") <> vbYes Then Exit Sub

    nextRow = wsB.Cells(wsB.Rows.Count, 1).End(xlUp).Row + 1
    If nextRow < 11 Then nextRow = 11      ' log table starts on row 11

    For r = 11 To 30                       ' order lines on Partner_Order
        If Left(CStr(wsO.Cells(r, 5).Value), 2) = "OK" Then
            wsB.Cells(nextRow, 1).Value = wsO.Range("B3").Value
            wsB.Cells(nextRow, 1).NumberFormat = "yyyy-mm-dd"
            wsB.Cells(nextRow, 2).Value = wsO.Range("B2").Value
            wsB.Cells(nextRow, 3).Value = wsO.Cells(r, 3).Value
            wsB.Cells(nextRow, 4).Formula = "=IFERROR(INDEX(Product_Master!$B:$B,MATCH(C" & nextRow & _
                                            ",Product_Master!$A:$A,0)),"""")"
            wsB.Cells(nextRow, 5).Value = wsO.Cells(r, 2).Value
            wsB.Cells(nextRow, 6).Formula = "=IFERROR(E" & nextRow & "*INDEX(Product_Master!$F:$F,MATCH(C" & _
                                            nextRow & ",Product_Master!$A:$A,0)),0)"
            wsB.Cells(nextRow, 6).NumberFormat = "#,##0.00"
            nextRow = nextRow + 1
            added = added + 1
        End If
    Next r

    ' Clear the order lines so the pending total resets to zero
    wsO.Range("A11:B30").ClearContents

    MsgBox added & " line(s) logged to the budget tracker.", vbInformation
End Sub
