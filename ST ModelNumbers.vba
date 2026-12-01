Option Explicit

' Module-level variables must sit above all Subs and Functions
Private modelCol As Range
Private totalHits As Long
Private unmatched As String

' ===== RUN THIS ONE =====
Sub ExtractAndCleanModelNumbers()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim msg As String

    ' Run on whichever sheet is currently active
    Set ws = ActiveSheet

    ' Find the last row in column A (row 1 assumed to be headers)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data found in column A.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' Insert the Model Number column, unless a previous run already added it
    If CStr(ws.Cells(1, 2).Value) <> "Model Number" Then
        ws.Columns(2).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
        ws.Cells(1, 2).Value = "Model Number"
    End If

    ' Step 1: extract
    For i = 2 To lastRow
        ws.Cells(i, 2).Value = ExtractModelNumber(CStr(ws.Cells(i, 1).Value))
    Next i

    ' Step 2: clean
    Set modelCol = ws.Range("B2:B" & lastRow)
    totalHits = 0
    unmatched = ""
    ApplyModelFixes

    Application.ScreenUpdating = True

    msg = "Model numbers extracted." & vbLf & "Cleaned " & totalHits & " cell(s)."
    If Len(unmatched) > 0 Then
        msg = msg & vbLf & vbLf & "No match (not in this data):" & unmatched
    End If
    MsgBox msg, vbInformation, "Model numbers"
End Sub

Private Function ExtractModelNumber(ByVal desc As String) As String
    Dim regex As Object
    Dim match As Object
    Dim result As String

    Set regex = CreateObject("VBScript.RegExp")
    ' Pattern to match model numbers (alphanumeric with dashes)
    regex.Pattern = "\b[A-Z]{1,}[A-Z0-9-]*[0-9]+[A-Z0-9-]*\b"
    regex.Global = True

    ' Append all potential model numbers, separated by commas
    For Each match In regex.Execute(desc)
        If result = "" Then
            result = match.Value
        Else
            result = result & ", " & match.Value
        End If
    Next match

    ExtractModelNumber = result
End Function

Private Sub ApplyModelFixes()
    ' ReplaceModel "exact extracted text", "clean model number"
    ' Add new fixes to this list
    ReplaceModel "DIA098E50B, DIB97IM50M", "DIB97IM50M"
    ReplaceModel "PCR915B91E, PCR9A5B90", "PCR9A5B90"
    ReplaceModel "GIN81AEF0G, GIN81AE3K", "GIN81AEF0G"
    ReplaceModel "H6040DECSP, H6040DECSP-T", "H6040DECSP"
    ReplaceModel "PRY626B70E, PRY6A6B70", "PRY6A6B70"
    ReplaceModel "KV694R, M3", "KV694R"
    ReplaceModel "DWP64CC60Z, DWW06W460B", "DWP64CC60Z"
    ReplaceModel "PRS926B70E, PRS9A6D70", "PRS9A6D70"
    ReplaceModel "DHZ5276, DWP94-50B", "DHZ5276"
    ReplaceModel "DWZ6HK1H4, DWK96PJ", "DWZ6HK1H4"
    ReplaceModel "F8, KIT2-D196, H37", "KIT2-D196"
    ReplaceModel "KV26N, M3", "KV26N"
    ReplaceModel "F3, D155, H16", "D155"
    ReplaceModel "DWZ6HP1U2, DWP64, DWP94-50M", "DWZ6HP1U2"
    ReplaceModel "DHZ2700, DHU665, DHU965", "DHZ2700"
    ReplaceModel "DIZ2CB1I4, DIB97", "DIZ2CB1I4"
    ReplaceModel "DWA0LK6A, DWK96", "DWA0LK6A"
    ReplaceModel "DHZ5385, DZZ2CB1B4", "DHZ5385"
    ReplaceModel "DWZ0DX0A0, DWB64", "DWZ0DX0A0"
    ReplaceModel "D233, H20", "D233"
    ReplaceModel "H9414, VBHS941X", "VBHS941X"
    ReplaceModel "DWZ0GK0A0, DWK96", "DWZ0GK0A0"
    ReplaceModel "H6404VGRM, VBHS6401X", "VBHS6401X"
    ReplaceModel "B640, CWBJ-26449, HAH902BG01, HAH602BG01", "CWBJ-26449"
    ReplaceModel "B642, KSC01BLMWW", "KSC01BLMWW"
    ReplaceModel "CWBJ-26449, HAH902BG01, HAH602BG01", "CWBJ-26449"
    ReplaceModel "KSG6P4MB, M3", "KSG6P4MB"
    ReplaceModel "DWW09W450B, DWP94BC50B", "DWP94BC50B"
End Sub

Private Sub ReplaceModel(ByVal findText As String, ByVal replaceText As String)
    Dim hits As Long

    hits = Application.WorksheetFunction.CountIf(modelCol, findText)
    If hits = 0 Then
        unmatched = unmatched & vbLf & "  " & findText
    Else
        modelCol.Replace What:=findText, Replacement:=replaceText, _
            LookAt:=xlWhole, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    End If
    totalHits = totalHits + hits
End Sub
