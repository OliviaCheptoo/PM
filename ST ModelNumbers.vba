Option Explicit

Sub ExtractAndCleanModelNumbers()
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long, cleanedCount As Long
    Dim extracted As String, cleaned As String

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data found in column A.", vbExclamation
        Exit Sub
    End If

    If CStr(ws.Cells(1, 2).Value) <> "Model Number" Then
        ws.Columns(2).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
        ws.Cells(1, 2).Value = "Model Number"
    End If

    For i = 2 To lastRow
        extracted = ExtractModelNumber(CStr(ws.Cells(i, 1).Value))
        cleaned = CleanModel(extracted)
        If cleaned <> extracted Then cleanedCount = cleanedCount + 1
        ws.Cells(i, 2).Value = cleaned
    Next i

    MsgBox "Done. Extracted AND cleaned." & vbLf & _
           "Cells cleaned: " & cleanedCount, vbInformation
End Sub

Private Function ExtractModelNumber(ByVal desc As String) As String
    Dim regex As Object, match As Object
    Dim result As String

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "\b[A-Z]{1,}[A-Z0-9-]*[0-9]+[A-Z0-9-]*\b"
    regex.Global = True

    For Each match In regex.Execute(desc)
        If result = "" Then
            result = match.Value
        Else
            result = result & ", " & match.Value
        End If
    Next match

    ExtractModelNumber = result
End Function

Private Function CleanModel(ByVal found As String) As String
    ' To add a fix: Case "EXTRACTED TEXT": CleanModel = "CLEAN MODEL"
    ' Type the extracted text in CAPITALS
    Select Case UCase$(found)
        Case "DIA098E50B, DIB97IM50M": CleanModel = "DIB97IM50M"
        Case "PCR915B91E, PCR9A5B90": CleanModel = "PCR9A5B90"
        Case "GIN81AEF0G, GIN81AE3K": CleanModel = "GIN81AEF0G"
        Case "H6040DECSP, H6040DECSP-T": CleanModel = "H6040DECSP"
        Case "PRY626B70E, PRY6A6B70": CleanModel = "PRY6A6B70"
        Case "KV694R, M3": CleanModel = "KV694R"
        Case "DWP64CC60Z, DWW06W460B": CleanModel = "DWP64CC60Z"
        Case "PRS926B70E, PRS9A6D70": CleanModel = "PRS9A6D70"
        Case "DHZ5276, DWP94-50B": CleanModel = "DHZ5276"
        Case "DWZ6HK1H4, DWK96PJ": CleanModel = "DWZ6HK1H4"
        Case "F8, KIT2-D196, H37": CleanModel = "KIT2-D196"
        Case "KV26N, M3": CleanModel = "KV26N"
        Case "F3, D155, H16": CleanModel = "D155"
        Case "DWZ6HP1U2, DWP64, DWP94-50M": CleanModel = "DWZ6HP1U2"
        Case "DHZ2700, DHU665, DHU965": CleanModel = "DHZ2700"
        Case "DIZ2CB1I4, DIB97": CleanModel = "DIZ2CB1I4"
        Case "DWA0LK6A, DWK96": CleanModel = "DWA0LK6A"
        Case "DHZ5385, DZZ2CB1B4": CleanModel = "DHZ5385"
        Case "DWZ0DX0A0, DWB64": CleanModel = "DWZ0DX0A0"
        Case "D233, H20": CleanModel = "D233"
        Case "H9414, VBHS941X": CleanModel = "VBHS941X"
        Case "DWZ0GK0A0, DWK96": CleanModel = "DWZ0GK0A0"
        Case "H6404VGRM, VBHS6401X": CleanModel = "VBHS6401X"
        Case "B640, CWBJ-26449, HAH902BG01, HAH602BG01": CleanModel = "CWBJ-26449"
        Case "B642, KSC01BLMWW": CleanModel = "KSC01BLMWW"
        Case "CWBJ-26449, HAH902BG01, HAH602BG01": CleanModel = "CWBJ-26449"
        Case "KSG6P4MB, M3": CleanModel = "KSG6P4MB"
        Case "DWW09W450B, DWP94BC50B": CleanModel = "DWP94BC50B"
        Case Else: CleanModel = found
    End Select
End Function
