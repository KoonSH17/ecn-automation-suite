Attribute VB_Name = "BCM"
'=============================================================================
' MODULE: BCM (Bill of Change Matrix)
' PURPOSE: Step 4 - Auto-populate BCM report from PDM List source
'
' Extracts and maps:
'   - ECN metadata (ECN number, date, drawing numbers, revision versions)
'   - Car variant table (material numbers, part markings, part numbers, DMC)
'   - Plant assignment per variant
'
' INPUT:   - ThisWorkbook (ChangeInfoMatrix) - contains BCM Info template
'          - PDM List (.xlsm)               - SAP/PDM export for the ECN
'
' OUTPUT:  - Populated BCM Info sheet, ready for engineering review
'=============================================================================

Option Explicit

Dim wbMain As Workbook, wbPDM As Workbook
Dim wsTemplate As Worksheet, wsTarget As Worksheet, wsPDM As Worksheet

Public Sub BCMinfo()

    With Application
        .ScreenUpdating = False
        .DisplayAlerts = False
        .EnableEvents = False
    End With

    Dim lastCol As Long, lastRow As Long

    ' --- Set up workbook references ---
    Set wbMain = ThisWorkbook
    Set wsTemplate = wbMain.Worksheets("BCM Info")      ' BCM template sheet
    Set wsTarget = wbMain.ActiveSheet                   ' User-selected car line tab

    lastRow = wsTemplate.Cells(wsTemplate.Rows.Count, 2).End(xlUp).Row

    ' --- Prompt user to select PDM List ---
    MsgBox "Select the PDM List file for this ECN.", vbInformation
    Dim file1 As String
    file1 = Application.GetOpenFilename("Excel files (*.xlsm),*.xlsm")

    If file1 = "False" Then
        MsgBox "No file selected. Operation cancelled.", vbExclamation
        Exit Sub
    End If

    Set wbPDM = Workbooks.Open(file1)
    Set wsPDM = wbPDM.Worksheets(1)    ' First sheet contains latest ECN data

    ' --- Clear existing BCM contents ---
    Call ClearTable.ClearBCMContents

    '=========================================================================
    ' SECTION 1: ECN General Metadata
    '=========================================================================

    ' ECN number (derived from sheet name, strip prefix and dashes)
    wsTemplate.Range("B1").Value = Replace(Mid(wsPDM.Name, 4), "-", "")

    ' Processing date
    wsTemplate.Range("B2").Value = Date

    ' Customer drawing number
    wsTemplate.Range("E1").Value = wsPDM.Range("D7").Value

    ' Internal drawing numbers
    wsTemplate.Range("E2:E3").Value = wsPDM.Range("C21:C22").Value

    ' Customer change/order number
    wsTemplate.Range("G1").Value = wsPDM.Range("H7").Value

    ' Customer and production revision versions
    wsTemplate.Range("G2:G3").Value = wsPDM.Range("F21:F22").Value

    '=========================================================================
    ' SECTION 2: Car Variant Table
    '=========================================================================

    lastCol = wsPDM.Cells(12, wsPDM.Columns.Count).End(xlToLeft).Column

    ' Description per BCM type
    CopyVariantData lastCol, 12, 1

    ' Flag SSP variants
    Dim variantRow As Range, variantCell As Range
    Set variantRow = wsPDM.Range("H11:" & wsPDM.Cells(11, wsPDM.Columns.Count).End(xlToLeft).Address)

    For Each variantCell In variantRow.Cells
        If InStr(1, variantCell.Value, "SSP", vbTextCompare) <> 0 Then
            wsTemplate.Cells(variantCell.Column - 1, 1).Value = _
                wsTemplate.Cells(variantCell.Column - 1, 1).Value & " SSP"
        End If
    Next variantCell

    ' Material numbers
    CopyVariantData lastCol, 19, 2

    ' Part markings
    CopyVariantData lastCol, 16, 3

    ' Part numbers
    CopyVariantData lastCol, 18, 4

    ' DMC content
    CopyVariantData lastCol, 17, 5

    ' Plant assignment
    CopyVariantData lastCol, 14, 7

    '=========================================================================
    ' SECTION 3: Cleanup
    '=========================================================================

    wbPDM.Close SaveChanges:=False

    With Application
        .ScreenUpdating = True
        .DisplayAlerts = True
        .EnableEvents = True
    End With

    MsgBox "BCM Info populated successfully. Please review before approval.", vbInformation

End Sub

'-----------------------------------------------------------------------------
' HELPER: Copy a data row from PDM List into BCM variant table column
'
' PARAMS:
'   lastCol     - last column with data in PDM sheet
'   sourceRow   - row number in PDM sheet to copy from
'   targetCol   - column index in BCM template to write to
'-----------------------------------------------------------------------------
Private Sub CopyVariantData(lastCol As Long, sourceRow As Long, targetCol As Long)

    Dim i As Long
    Dim dataRange As Variant

    ' Read source row from PDM sheet into array (columns H onward)
    dataRange = wsPDM.Range(wsPDM.Cells(sourceRow, 8), wsPDM.Cells(sourceRow, lastCol)).Value

    ' Write to BCM template column
    For i = 1 To UBound(dataRange, 2)
        wsTemplate.Cells(i + 3, targetCol).Value = dataRange(1, i)
    Next i

End Sub
