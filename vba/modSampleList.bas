Attribute VB_Name = "modSampleList"
Option Explicit

' Rebuilds the product dropdown partners pick from.
' Only products marked "Can sample? = Yes" on Product_Master make the list,
' so discontinued or wrong-size items can't be ordered in the first place.

Public Sub RefreshSampleList()
    Dim wsM As Worksheet, wsL As Worksheet
    Dim r As Long, lastRow As Long, outRow As Long

    Set wsM = ThisWorkbook.Worksheets("Product_Master")
    Set wsL = ThisWorkbook.Worksheets("Lists")

    lastRow = wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row
    wsL.Range("G2:G1000").ClearContents

    outRow = 2
    For r = 2 To lastRow
        If wsM.Cells(r, 9).Value = "Yes" Then
            wsL.Cells(outRow, 7).Value = wsM.Cells(r, 2).Value
            outRow = outRow + 1
        End If
    Next r

    If outRow = 2 Then
        MsgBox "No products are marked as sampleable. Check the Status column on Product_Master.", vbExclamation
        Exit Sub
    End If

    ' Point the dropdown at the new list
    ThisWorkbook.Names("SampleList").RefersTo = "=Lists!$G$2:$G$" & (outRow - 1)

    MsgBox (outRow - 2) & " products are now available to partners.", vbInformation
End Sub
