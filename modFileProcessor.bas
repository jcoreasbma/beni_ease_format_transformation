Attribute VB_Name = "modFileProcessor"
Option Explicit

Public Sub ProcessBeniFiles()

    Dim inputFolder As String, outputFolder As String, fileName As String

    inputFolder = "C:\Users\JonathanCorea\Documents\Beni Files\"
    outputFolder = "C:\Users\JonathanCorea\Documents\Beni output\"

    fileName = Dir(inputFolder & "*.xlsx")

    Do While fileName <> ""
        ProcessSingleFile inputFolder & fileName, outputFolder
        fileName = Dir
    Loop

End Sub


Public Sub ProcessSingleFile(ByVal fullPath As String, _
                            ByVal outputFolder As String)

    Dim wb As Workbook, ws As Worksheet
    Dim inputData As Variant, outputData As Variant
    Dim lastRow As Long, lastCol As Long

    Set wb = Workbooks.Open(fullPath, ReadOnly:=True)
    Set ws = wb.Sheets(1)

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    inputData = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value

    wb.Close False

    outputData = RunExpandedPipeline_Array(inputData)

    Dim savePath As String, baseName As String

    baseName = Mid(fullPath, InStrRev(fullPath, "\") + 1)
    baseName = Left(baseName, InStrRev(baseName, ".") - 1)

    savePath = outputFolder & baseName & "_" & _
               Format(Now, "yyyymmddhhmm") & ".csv"

    WriteArrayToCSV outputData, savePath

End Sub


Public Sub WriteArrayToCSV(ByVal arr As Variant, ByVal path As String)

    Dim fNum As Integer, r As Long, c As Long
    Dim lineStr As String

    fNum = FreeFile
    Open path For Output As #fNum

    For r = LBound(arr, 1) To UBound(arr, 1)

        lineStr = ""

        For c = LBound(arr, 2) To UBound(arr, 2)
            Dim val As String
            val = """" & Replace(CStr(arr(r, c)), """", """""") & """"

            If c = LBound(arr, 2) Then
                lineStr = val
            Else
                lineStr = lineStr & "," & val
            End If
        Next c

        Print #fNum, lineStr

    Next r

    Close #fNum

End Sub

