Attribute VB_Name = "ComparePN"
'=============================================================================
' MODULE: ComparePN
' PURPOSE: Step 1 - Compare old vs. new part numbers from CATIA-generated data
'          Flags additions, deletions, and revisions with colour coding
'
' INPUT:   - ThisWorkbook (ChangeInfoMatrix) - contains current SAP part list
'          - CATIA-generated Excel export    - contains new/updated part data
'
' OUTPUT:  - Colour-coded SAP sheet:
'              GREEN  = new part added
'              RED    = part deleted
'              YELLOW = part number revised
'=============================================================================

Option Explicit

Public Sub Step1_ComparePartNumbers()

    Application.ScreenUpdating = False

    ' --- Call sub to create new SAP Excel from source files ---
    Call NewPN.StepA_CreateNewPartRecord

    Dim i As Long, j As Long
    Dim wbMain As Workbook, wbCATIA As Workbook
    Dim wsMain As Worksheet, wsCATIA As Worksheet

    Set wbMain = ThisWorkbook
    Set wsMain = wbMain.Worksheets(1)   ' Active SAP tracking sheet

    ' --- Unmerge header row before processing ---
    Dim headerRange As Range
    Dim cell As Range

    Set headerRange = wsMain.Range("A10:" & wsMain.Cells(10, wsMain.Columns.Count).End(xlToLeft).Address)

    For Each cell In headerRange.Cells
        If cell.MergeCells Then
            Dim mergedArea As Range
            Set mergedArea = cell.MergeArea
            cell.MergeCells = False
            mergedArea.Value = cell.Value
        End If
    Next cell

    ' --- Read current part numbers from SAP sheet (row 18 onward) ---
    Dim lastCol As Long
    lastCol = wsMain.Cells(18, wsMain.Columns.Count).End(xlToLeft).Column

    Dim partNumbers() As Variant
    ReDim partNumbers(1 To 2, 1 To lastCol - 7)

    For i = 1 To lastCol - 7
        partNumbers(1, i) = wsMain.Range("H18").Offset(0, i - 1).Value  ' Part number
        partNumbers(2, i) = wsMain.Range("H10").Offset(0, i - 1).Value  ' Status
    Next i

    ' --- Read new data from CATIA-generated workbook ---
    Set wbCATIA = Workbooks(Workbooks.Count)   ' Last opened workbook
    wbCATIA.Activate
    Set wsCATIA = wbCATIA.Worksheets("Generated Data")

    Dim numRows As Long
    numRows = wsCATIA.Range("A1").CurrentRegion.Rows.Count

    Dim newData() As Variant
    ReDim newData(1 To numRows, 1 To 4)

    For i = 1 To numRows
        newData(i, 1) = wsCATIA.Cells(i, 1).Value  ' New part number
        newData(i, 2) = wsCATIA.Cells(i, 2).Value  ' Description
        newData(i, 3) = wsCATIA.Cells(i, 3).Value  ' Deletion flag
        newData(i, 4) = wsCATIA.Cells(i, 4).Value  ' Car variant
    Next i

    ' --- Compare and apply colour coding ---
    wbMain.Activate

    Dim found As Boolean

    For i = 1 To UBound(newData, 1)
        found = False

        For j = 1 To UBound(partNumbers, 2)

            If newData(i, 1) = partNumbers(1, j) Then
                found = True

                If newData(i, 3) = "D" Then
                    ' Part marked for deletion
                    wsMain.Cells(18, j + 7).Interior.Color = RGB(255, 0, 0)   ' RED
                Else
                    ' Part exists and unchanged
                    wsMain.Cells(18, j + 7).Interior.ColorIndex = xlNone
                End If

                Exit For
            End If
        Next j

        If Not found And newData(i, 3) <> "D" Then
            ' New part number not in current list
            ' (append logic handled in UpdatePN module)
        End If

    Next i

    ' --- Flag revised part numbers in YELLOW ---
    For j = 1 To UBound(partNumbers, 2)
        If partNumbers(2, j) = "REVISED" Then
            wsMain.Cells(18, j + 7).Interior.Color = RGB(255, 255, 0)   ' YELLOW
        End If
    Next j

    Application.ScreenUpdating = True
    MsgBox "Step 1 complete. Review colour-coded changes before running Step 2.", vbInformation

End Sub
