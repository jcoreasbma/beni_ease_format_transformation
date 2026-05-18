Attribute VB_Name = "modUtilities"
Option Explicit

' SAFE STRING
Public Function SafeString(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        SafeString = ""
    Else
        SafeString = CStr(v)
    End If
End Function

' HEADER NORMALIZATION
Public Function NormalizeHeader(ByVal headerText As String) As String
    Dim s As String, p As Long

    s = SafeString(headerText)

    s = Replace(s, "*", "")
    s = Replace(s, "_", " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")

    p = InStr(s, "(")
    If p > 0 Then s = Left$(s, p - 1)

    s = Application.WorksheetFunction.Trim(s)
    NormalizeHeader = LCase$(s)
End Function

' GENERIC NORMALIZER (FOR SETTINGS LOOKUP)
Public Function NormalizeKey(ByVal s As String) As String
    s = LCase$(SafeString(s))
    s = Replace(s, " ", "")
    s = Replace(s, "+", "")
    s = Replace(s, "-", "")
    s = Replace(s, "/", "")
    s = Replace(s, "(", "")
    s = Replace(s, ")", "")
    NormalizeKey = s
End Function
