Attribute VB_Name = "modSchemaResolution"
Option Explicit

Public Function ResolveColumn(ByVal hdrIdx As Object, _
                             ByVal name As String, _
                             ByVal aliases As Variant) As Long

    Dim key As String
    key = NormalizeHeader(name)

    If hdrIdx.Exists(key) Then
        ResolveColumn = hdrIdx(key)
        Exit Function
    End If

    Dim i As Long
    For i = LBound(aliases) To UBound(aliases)
        key = NormalizeHeader(aliases(i))
        If hdrIdx.Exists(key) Then
            ResolveColumn = hdrIdx(key)
            Exit Function
        End If
    Next i

    Err.Raise 515, , "Missing column: " & name
End Function


