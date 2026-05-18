Attribute VB_Name = "modPipeline"
Option Explicit

Public Function RunExpandedPipeline_Array(ByVal inputData As Variant) As Variant

    Dim headerIndex As Object, outputHeaderIndex As Object
    Dim settingsDict As Object
    Dim empDict As Object
    Dim outputData() As Variant

    Dim wsOutput As Worksheet
    Set wsOutput = ThisWorkbook.Worksheets("Output")

    Dim lastRow As Long, lastCol As Long, lastOutCol As Long
    Dim r As Long, c As Long

    lastRow = UBound(inputData, 1)
    lastCol = UBound(inputData, 2)
    lastOutCol = wsOutput.Cells(1, wsOutput.Columns.Count).End(xlToLeft).Column

    Set headerIndex = CreateObject("Scripting.Dictionary")

    ' Normalize input headers
    For c = 1 To lastCol
        inputData(1, c) = NormalizeHeader(inputData(1, c))
        headerIndex(inputData(1, c)) = c
    Next c

    ' Build Output header index
    Set outputHeaderIndex = CreateObject("Scripting.Dictionary")
    Dim headerRow As Variant
    headerRow = wsOutput.Range("A1").Resize(1, lastOutCol).Value

    For c = 1 To lastOutCol
        outputHeaderIndex(NormalizeHeader(headerRow(1, c))) = c
    Next c

    ' Resolve important columns
    Dim colSSN As Long, colEID As Long
    Dim colFirstName As Long, colLastName As Long
    Dim colDOB As Long, colGender As Long
    Dim colAddress1 As Long, colAddress2 As Long
    Dim colCity As Long, colState As Long
    Dim colZip As Long
    Dim colRel As Long
    Dim colHire As Long, colEmail As Long
    Dim colMedPlan As Long, colMedTier As Long, ColEffecDate As Long

    colFirstName = ResolveColumn(headerIndex, "first name", Array())
    colLastName = ResolveColumn(headerIndex, "last name", Array())
    colEID = ResolveColumn(headerIndex, "eid", Array())
    colRel = ResolveColumn(headerIndex, "relationship", Array())
    colSSN = ResolveColumn(headerIndex, "ssn", Array())
    colHire = ResolveColumn(headerIndex, "hire date", Array())
    colGender = ResolveColumn(headerIndex, "gender", Array())
    colEmail = ResolveColumn(headerIndex, "email", Array())
    colAddress1 = ResolveColumn(headerIndex, "address 1", Array())
    colAddress2 = ResolveColumn(headerIndex, "address 2", Array())
    colCity = ResolveColumn(headerIndex, "city", Array())
    colState = ResolveColumn(headerIndex, "state", Array())
    colZip = ResolveColumn(headerIndex, "zip", Array())
    colDOB = ResolveColumn(headerIndex, "dob", Array("date of birth"))
    colMedPlan = ResolveColumn(headerIndex, "medical plan", Array())
    colMedTier = ResolveColumn(headerIndex, "tier", Array())
    ColEffecDate = ResolveColumn(headerIndex, "medical effective date", Array())
    

    Set settingsDict = LoadSettingsDictionary()
    Set empDict = CreateObject("Scripting.Dictionary")

    ReDim outputData(1 To lastRow, 1 To lastOutCol)

    ' Copy headers
    For c = 1 To lastOutCol
        outputData(1, c) = headerRow(1, c)
    Next c

    ' Process rows
    For r = 2 To lastRow

        Dim eidKey As String, relKey As String
        eidKey = SafeString(inputData(r, colEID))
        relKey = NormalizeKey(inputData(r, colRel))

        ' Store employee values
        If relKey = "employee" Then
            Dim empVals As Object
            Set empVals = CreateObject("Scripting.Dictionary")
            empVals("hire_date") = inputData(r, colHire)
            empVals("email") = inputData(r, colEmail)
            
            If empDict.Exists(eidKey) Then
                Set empDict(eidKey) = empVals
            Else
                empDict.Add eidKey, empVals
            End If

        End If

        Dim outCol As Variant
        For Each outCol In outputHeaderIndex.Keys

            Dim colIdx As Long
            colIdx = outputHeaderIndex(outCol)

            Select Case outCol

                Case "hire date"
                    If empDict.Exists(eidKey) Then
                        outputData(r, colIdx) = empDict(eidKey)("hire_date")
                    Else
                        outputData(r, colIdx) = inputData(r, colHire)
                    End If

                Case "email"
                    If empDict.Exists(eidKey) Then
                        outputData(r, colIdx) = empDict(eidKey)("email")
                    Else
                        outputData(r, colIdx) = inputData(r, colEmail)
                    End If

                Case "coverage details"
                    MapSettingValue settingsDict, outCol, inputData(r, colMedTier), outputData, r, colIdx

                Case "plan admin name", "plan display name"
                    MapSettingValue settingsDict, outCol, inputData(r, colMedPlan), outputData, r, colIdx

                Case "relationship code"
                    MapSettingValue settingsDict, outCol, inputData(r, colRel), outputData, r, colIdx

                Case Else
                    If headerIndex.Exists(outCol) Then
                        outputData(r, colIdx) = inputData(r, headerIndex(outCol))
                    End If

            End Select

        Next outCol

    Next r

    RunExpandedPipeline_Array = outputData

End Function


' Generic Mapping Helper ?
Private Sub MapSettingValue(ByRef settingsDict As Object, _
                            ByVal outCol As String, _
                            ByVal rawValue As Variant, _
                            ByRef outputData As Variant, _
                            ByVal r As Long, ByVal colIdx As Long)

    Dim key As String
    key = NormalizeKey(rawValue)

    If settingsDict.Exists(outCol) Then
        If settingsDict(outCol).Exists(key) Then
            outputData(r, colIdx) = settingsDict(outCol)(key)
        Else
            Debug.Print "Unmapped:", outCol, key
        End If
    End If

End Sub


