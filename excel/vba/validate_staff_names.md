# VALIDATE STAFF NAMES

- Convert line breaks to semicolons.
- Replace tabs and special spaces with standard spaces.
- Split the input into staff names.
- Remove leading and trailing spaces.
- Remove blank entries.
- Return an array of names.
- Return False for empty input.

```vba
Option Explicit

Private Const title As String = "Staff Name Validation"

Public Function parse_staff_names( _
    ByVal input_text As String, _
    ByRef names As Variant) As Boolean

    Dim parts()    As String
    Dim parsed()   As String
    Dim staff_name As String
    Dim count      As Long
    Dim i          As Long

    names = Empty

    input_text = Replace$(input_text, vbCrLf, ";")
    input_text = Replace$(input_text, vbCr, ";")
    input_text = Replace$(input_text, vbLf, ";")

    input_text = Replace$(input_text, vbTab, " ")
    input_text = Replace$(input_text, ChrW(160), " ")

    If Len(Trim$(input_text)) = 0 Then Exit Function

    parts = Split(input_text, ";")

    ReDim parsed(0 To UBound(parts))

    For i = LBound(parts) To UBound(parts)

        staff_name = Trim$(parts(i))

        If Len(staff_name) > 0 Then
            parsed(count) = staff_name
            count = count + 1
        End If

    Next i

    If count = 0 Then Exit Function

    ReDim Preserve parsed(0 To count - 1)

    names = parsed
    parse_staff_names = True

End Function

Public Sub test_parse_staff_names()

    Dim names      As Variant
    Dim input_text As String
    Dim i          As Long

    For i = 1 To 100
        input_text = input_text & _
            "Employee Name " & i & vbCrLf
    Next i

    Debug.Assert Len(input_text) > 1024
    Debug.Assert parse_staff_names(input_text, names)
    Debug.Assert UBound(names) + 1 = 100
    Debug.Assert names(0) = "Employee Name 1"
    Debug.Assert names(99) = "Employee Name 100"

    Debug.Assert parse_staff_names( _
        " John Smith ; Jane Doe ", names)

    Debug.Assert Join(names, ";") = "John Smith;Jane Doe"

    Debug.Assert parse_staff_names( _
        "John Smith;" & vbCrLf & _
        "Jane Doe" & vbLf & _
        "Robert Jones;;", names)

    Debug.Assert UBound(names) + 1 = 3

    Debug.Assert parse_staff_names( _
        vbTab & "John Smith" & ChrW(160), names)

    Debug.Assert names(0) = "John Smith"

    Debug.Assert parse_staff_names("John Smith", names)
    Debug.Assert UBound(names) = 0

    Debug.Assert Not parse_staff_names("", names)
    Debug.Assert Not parse_staff_names("   ", names)
    Debug.Assert Not parse_staff_names(";;;", names)
    Debug.Assert Not parse_staff_names(vbCrLf, names)
    Debug.Assert Not parse_staff_names(vbTab, names)
    Debug.Assert IsEmpty(names)

    MsgBox "All staff name parsing tests passed.", _
        vbInformation, title

End Sub
```
