Attribute VB_Name = "ClearTable"
'=============================================================================
' MODULE: ClearTable
' PURPOSE: Utility - Clear BCM content fields while preserving formatting
'
' Clears data cells only; does not touch borders, colours, or merged cells.
' Called before re-populating BCM Info to prevent stale data carry-over.
'=============================================================================

Option Explicit

Public Sub ClearBCMContents()

    Dim wsTemplate As Worksheet
    Set wsTemplate = ThisWorkbook.Worksheets("BCM Info")

    ' Clear ECN metadata fields
    wsTemplate.Range("B1:B2").ClearContents
    wsTemplate.Range("E1:E3").ClearContents
    wsTemplate.Range("G1:G3").ClearContents

    ' Clear car variant table (rows 4 onward, columns 1-8)
    Dim lastRow As Long
    lastRow = wsTemplate.Cells(wsTemplate.Rows.Count, 1).End(xlUp).Row

    If lastRow >= 4 Then
        wsTemplate.Range(wsTemplate.Cells(4, 1), wsTemplate.Cells(lastRow, 8)).ClearContents
    End If

End Sub
