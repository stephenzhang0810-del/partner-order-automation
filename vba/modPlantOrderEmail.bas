Attribute VB_Name = "modPlantOrderEmail"
Option Explicit

' Drafts the order email to the plant from the Plant_Order tab.
' The email opens in Outlook for a final look. Nothing is sent automatically.

Public Sub DraftPlantOrderEmail()
    Dim wsPlant As Worksheet, wsLists As Worksheet
    Dim status As String

    Set wsPlant = ThisWorkbook.Worksheets("Plant_Order")
    Set wsLists = ThisWorkbook.Worksheets("Lists")

    ' Only clean orders go out
    status = CStr(ThisWorkbook.Names("OrderStatus").RefersToRange.Value)
    If status <> "READY TO SEND" Then
        MsgBox "This order isn't ready yet." & vbCrLf & status & vbCrLf & vbCrLf & _
               "Open the Checks tab to see what needs fixing.", vbExclamation, "Not ready"
        Exit Sub
    End If

    ' Build the order table
    Dim body As String, r As Long, lineCount As Long, totalCases As Double
    body = "<p>Hi team,</p><p>Sample order below. Let me know if anything is short.</p>" & _
           "<table border='1' cellpadding='4' cellspacing='0' " & _
           "style='border-collapse:collapse;font-family:Calibri,Arial;font-size:11pt'>" & _
           "<tr style='background:#1F3A5F;color:#FFFFFF'>" & _
           "<th>Plant code</th><th>Description</th><th>Cases</th></tr>"

    For r = 10 To 29                      ' order lines on Plant_Order
        If Len(CStr(wsPlant.Cells(r, 2).Value)) > 0 Then
            body = body & "<tr><td>" & wsPlant.Cells(r, 2).Value & "</td>" & _
                          "<td>" & wsPlant.Cells(r, 3).Value & "</td>" & _
                          "<td align='right'>" & wsPlant.Cells(r, 4).Value & "</td></tr>"
            lineCount = lineCount + 1
            totalCases = totalCases + CDbl(wsPlant.Cells(r, 4).Value)
        End If
    Next r

    body = body & "<tr><td></td><td><b>Total cases</b></td>" & _
                  "<td align='right'><b>" & totalCases & "</b></td></tr></table>"

    body = body & "<p><b>Ship for:</b> " & wsPlant.Range("B2").Value & "<br>" & _
                  "<b>Ship to:</b> " & wsPlant.Range("B3").Value & "<br>" & _
                  "<b>Contact:</b> " & wsPlant.Range("B4").Value & "<br>" & _
                  "<b>Deliver on:</b> " & Format(wsPlant.Range("B5").Value, "dddd, mmmm d, yyyy") & "<br>" & _
                  "<b>PO reference:</b> " & wsPlant.Range("B6").Value & "</p><p>Thanks!</p>"

    ' Open Outlook (reuse it if it's already running)
    Dim olApp As Object, mail As Object
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0

    If olApp Is Nothing Then
        MsgBox "Couldn't open Outlook on this computer.", vbCritical
        Exit Sub
    End If

    Set mail = olApp.CreateItem(0)        ' 0 = mail item
    With mail
        .To = wsLists.Range("E2").Value   ' plant order inbox, set on the Lists tab
        .Subject = "Sample order " & wsPlant.Range("B6").Value & " | " & _
                   wsPlant.Range("B2").Value & " | " & lineCount & " lines, " & totalCases & " cases"
        .Display                          ' show first so Outlook adds the default signature
        .HTMLBody = body & .HTMLBody
    End With
End Sub
