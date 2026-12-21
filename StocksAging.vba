
Option Explicit

'Updates the WORKINGS sheet from the two aging detail sheets in the same workbook.
'Output: one row per existing WORKINGS item code, with 10 aging-period columns
'starting at PA. Each cell contains locations, Qty and Val on one continuous line.

Public Sub UpdateAgedInventory()

    Const WORKINGS_SHEET As String = "WORKINGS"
    Const AGING120_SHEET As String = "Aging >120 Details"
    Const AGING365_SHEET As String = "Aging >365 Details"
    Const HEADER_ROW As Long = 3
    Const FIRST_DATA_ROW As Long = 4
    Const ITEM_CODE_COL As Long = 4          'Column D
    Const OUTPUT_FIRST_COL As Long = 417     'Column PA

    Dim wb As Workbook
    Dim wsWork As Worksheet, ws120 As Worksheet, ws365 As Worksheet
    Dim itemData As Object, locationData As Object
    Dim itemKey As String, locationName As String
    Dim lastRow As Long, r As Long, workLastRow As Long
    Dim period As Long, qCol As Long, vCol As Long
    Dim valuesArr As Variant
    Dim itemKeys As Variant, locationKeys As Variant
    Dim outputText As String, lineText As String
    Dim i As Long, j As Long
    Dim headers As Variant
    Dim oldCalc As XlCalculation

    On Error GoTo CleanFail

    Set wb = ThisWorkbook
    Set wsWork = wb.Worksheets(WORKINGS_SHEET)
    Set ws120 = wb.Worksheets(AGING120_SHEET)
    Set ws365 = wb.Worksheets(AGING365_SHEET)

    Set itemData = CreateObject("Scripting.Dictionary")
    itemData.CompareMode = vbTextCompare

    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    '------------------------------------------------------------
    'Read Aging >120 Details:
    'Item code = E, Location = B
    'Qty = N:R, Value = T:X
    '------------------------------------------------------------
    lastRow = ws120.Cells(ws120.Rows.Count, "E").End(xlUp).Row

    For r = 2 To lastRow
        itemKey = CleanItemCode(ws120.Cells(r, "E").Value)
        locationName = Trim$(CStr(ws120.Cells(r, "B").Value))

        If Len(itemKey) > 0 And Len(locationName) > 0 Then
            Set locationData = GetLocationDictionary(itemData, itemKey)

            For period = 0 To 4
                qCol = 14 + period     'N:R
                vCol = 20 + period     'T:X
                AddQtyAndValue locationData, locationName, period, _
                    ws120.Cells(r, qCol).Value, ws120.Cells(r, vCol).Value
            Next period
        End If
    Next r

    '------------------------------------------------------------
    'Read Aging >365 Details:
    'Item code = K, Location = H
    'Qty = U:Y, Value = AA:AE
    '------------------------------------------------------------
    lastRow = ws365.Cells(ws365.Rows.Count, "K").End(xlUp).Row

    For r = 2 To lastRow
        itemKey = CleanItemCode(ws365.Cells(r, "K").Value)
        locationName = Trim$(CStr(ws365.Cells(r, "H").Value))

        If Len(itemKey) > 0 And Len(locationName) > 0 Then
            Set locationData = GetLocationDictionary(itemData, itemKey)

            For period = 0 To 4
                qCol = 21 + period     'U:Y
                vCol = 27 + period     'AA:AE
                AddQtyAndValue locationData, locationName, period + 5, _
                    ws365.Cells(r, qCol).Value, ws365.Cells(r, vCol).Value
            Next period
        End If
    Next r

    'Output headers in PA:PJ.
    headers = Array( _
        "0 - 30 (>120)", _
        "31 - 60 (>120)", _
        "61 - 90 (>120)", _
        "91 - 120 (>120)", _
        "121 Above (>120)", _
        "0 - 90 (>365)", _
        "91 - 180 (>365)", _
        "181 - 270 (>365)", _
        "271 - 365 (>365)", _
        "365 Above (>365)")

    For period = 0 To 9
        wsWork.Cells(HEADER_ROW, OUTPUT_FIRST_COL + period).Value = headers(period)
    Next period

    workLastRow = wsWork.Cells(wsWork.Rows.Count, ITEM_CODE_COL).End(xlUp).Row

    'Clear only the output area for rows that have an item code.
    For r = FIRST_DATA_ROW To workLastRow
        itemKey = CleanItemCode(wsWork.Cells(r, ITEM_CODE_COL).Value)
        If Len(itemKey) > 0 Then
            wsWork.Range(wsWork.Cells(r, OUTPUT_FIRST_COL), _
                         wsWork.Cells(r, OUTPUT_FIRST_COL + 9)).ClearContents
        End If
    Next r

    'Write one output row for each matching item code already in WORKINGS.
    For r = FIRST_DATA_ROW To workLastRow
        itemKey = CleanItemCode(wsWork.Cells(r, ITEM_CODE_COL).Value)

        If Len(itemKey) > 0 And itemData.Exists(itemKey) Then
            Set locationData = itemData(itemKey)
            locationKeys = locationData.Keys

            For period = 0 To 9
                outputText = vbNullString

                For j = LBound(locationKeys) To UBound(locationKeys)
                    locationName = CStr(locationKeys(j))
                    valuesArr = locationData(locationName)

                    If Abs(CDbl(valuesArr(period))) > 0.0000001 Or _
                       Abs(CDbl(valuesArr(period + 10))) > 0.0000001 Then

                        lineText = locationName & ": Qty " & _
                            FormatNumberForCell(valuesArr(period)) & _
                            " / Val " & FormatNumberForCell(valuesArr(period + 10))

                        If Len(outputText) > 0 Then outputText = outputText & "; "
                        outputText = outputText & lineText
                    End If
                Next j

                With wsWork.Cells(r, OUTPUT_FIRST_COL + period)
                    'A single space in otherwise empty cells blocks text overflow
                    'from the cell to the left without changing the visible layout.
                    If Len(outputText) = 0 Then
                        .Value = " "
                    Else
                        .Value = outputText
                    End If
                    .WrapText = False
                    .ShrinkToFit = False
                    .HorizontalAlignment = xlLeft
                    .VerticalAlignment = xlCenter
                End With
            Next period
        End If
    Next r

    'Readable column widths. Row heights are left unchanged to preserve the PSI layout.
    wsWork.Range(wsWork.Cells(HEADER_ROW, OUTPUT_FIRST_COL), _
                 wsWork.Cells(HEADER_ROW, OUTPUT_FIRST_COL + 9)).Font.Bold = True
    With wsWork.Range(wsWork.Cells(FIRST_DATA_ROW, OUTPUT_FIRST_COL), _
                      wsWork.Cells(workLastRow, OUTPUT_FIRST_COL + 9))
        .WrapText = False
        .ShrinkToFit = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    'Block overflow from the final output column (PJ) into PK.
    'Only place an invisible-looking space where PK is genuinely empty.
    For r = FIRST_DATA_ROW To workLastRow
        itemKey = CleanItemCode(wsWork.Cells(r, ITEM_CODE_COL).Value)
        If Len(itemKey) > 0 Then
            If Len(CStr(wsWork.Cells(r, OUTPUT_FIRST_COL + 10).Value)) = 0 Then
                wsWork.Cells(r, OUTPUT_FIRST_COL + 10).Value = " "
            End If
        End If
    Next r

    'Apply full thin black borders to the header and all output cells.
    If workLastRow >= HEADER_ROW Then
        With wsWork.Range(wsWork.Cells(HEADER_ROW, OUTPUT_FIRST_COL), _
                          wsWork.Cells(workLastRow, OUTPUT_FIRST_COL + 9)).Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = vbBlack
        End With
    End If

    For period = 0 To 9
        wsWork.Columns(OUTPUT_FIRST_COL + period).ColumnWidth = 25
    Next period

    MsgBox "Aged inventory has been updated in WORKINGS (columns PA:PJ).", vbInformation

CleanExit:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = oldCalc
    Exit Sub

CleanFail:
    MsgBox "The aged inventory update could not be completed: " & Err.Description, vbExclamation
    Resume CleanExit

End Sub

Private Function GetLocationDictionary(ByVal itemData As Object, _
                                       ByVal itemKey As String) As Object
    Dim locationData As Object

    If Not itemData.Exists(itemKey) Then
        Set locationData = CreateObject("Scripting.Dictionary")
        locationData.CompareMode = vbTextCompare
        itemData.Add itemKey, locationData
    Else
        Set locationData = itemData(itemKey)
    End If

    Set GetLocationDictionary = locationData
End Function

Private Sub AddQtyAndValue(ByVal locationData As Object, _
                           ByVal locationName As String, _
                           ByVal periodIndex As Long, _
                           ByVal qtyValue As Variant, _
                           ByVal valValue As Variant)

    Dim valuesArr As Variant

    If locationData.Exists(locationName) Then
        valuesArr = locationData(locationName)
    Else
        ReDim valuesArr(0 To 19)
    End If

    If IsNumeric(qtyValue) And Not IsEmpty(qtyValue) Then
        valuesArr(periodIndex) = CDbl(valuesArr(periodIndex)) + CDbl(qtyValue)
    End If

    If IsNumeric(valValue) And Not IsEmpty(valValue) Then
        valuesArr(periodIndex + 10) = CDbl(valuesArr(periodIndex + 10)) + CDbl(valValue)
    End If

    If locationData.Exists(locationName) Then
        locationData(locationName) = valuesArr
    Else
        locationData.Add locationName, valuesArr
    End If
End Sub

Private Function CleanItemCode(ByVal value As Variant) As String
    If IsError(value) Or IsEmpty(value) Then
        CleanItemCode = vbNullString
    Else
        CleanItemCode = Trim$(CStr(value))
    End If
End Function

Private Function FormatNumberForCell(ByVal value As Variant) As String
    If IsNumeric(value) Then
        FormatNumberForCell = Format$(CDbl(value), "#,##0.##")
    Else
        FormatNumberForCell = "0"
    End If
End Function
