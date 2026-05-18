Attribute VB_Name = "modSettings"
Option Explicit

Public Function LoadSettingsDictionary() As Object

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Settings")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    Dim i As Long
    For i = 2 To lastRow

        Dim outCol As String
        Dim inVal As String
        Dim outVal As String

        outCol = NormalizeHeader(ws.Cells(i, 1).Value)
        inVal = NormalizeKey(ws.Cells(i, 2).Value)
        outVal = ws.Cells(i, 3).Value

        If outCol <> "" And inVal <> "" Then

            If Not dict.Exists(outCol) Then
                dict.Add outCol, CreateObject("Scripting.Dictionary")
            End If

            dict(outCol)(inVal) = outVal

        End If

    Next i

    Set LoadSettingsDictionary = dict

End Function

