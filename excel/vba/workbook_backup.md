# WORKBOOK BACKUP

- Read the backup folder from the named range.
- Normalize and validate the folder path.
- Show a warning if the path is missing or invalid.
- Create missing folders.
- Save a workbook copy with a monthly file name.
- Log progress and show a success or error message.

```vba
Option Explicit

Public Sub save_workbook_copy()

    Const folder_name  As String = "backup.folder_path"
    Const file_prefix  As String = "Transaction Report"
    Const dialog_title As String = "Save Workbook Copy"

    Dim backup_folder As String
    Dim backup_file   As String

    On Error GoTo error_handler

    Debug.Print vbCrLf & Now & " | Starting workbook backup"

    backup_folder = normalize_folder_path(get_backup_folder(folder_name))

    If Len(backup_folder) = 0 Then
        MsgBox "The backup folder path is missing or blank.", _
            vbExclamation, dialog_title
        Exit Sub
    End If

    If Not is_valid_folder_path(backup_folder) Then
        MsgBox "Invalid backup folder path:" & vbCrLf & _
            backup_folder, vbExclamation, dialog_title
        Exit Sub
    End If

    ensure_folder_exists backup_folder

    backup_file = backup_folder & "\" & file_prefix & " _ " & _
        Format$(Date, "yyyy-mm") & ".xlsm"

    Debug.Print "Saving backup: " & backup_file

    ThisWorkbook.SaveCopyAs backup_file

    Debug.Print "Backup complete: " & backup_file

    MsgBox "Workbook copy created:" & vbCrLf & vbCrLf & _
        backup_file, vbInformation, dialog_title

    Exit Sub

error_handler:
    Debug.Print "Backup failed [" & Err.Number & "]: " & _
        Err.Description

    MsgBox "Unable to create workbook copy." & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, _
        vbCritical, dialog_title

End Sub

Private Function get_backup_folder(ByVal range_name As String) As String

    Dim named_range  As Range
    Dim folder_value As Variant

    On Error Resume Next
    Set named_range = ThisWorkbook.Names(range_name).RefersToRange
    On Error GoTo 0

    If named_range Is Nothing Then Exit Function

    If named_range.Cells.CountLarge <> 1 Then Exit Function

    folder_value = named_range.Value2

    If IsError(folder_value) Then Exit Function
    If IsNull(folder_value) Then Exit Function

    get_backup_folder = Trim$(CStr(folder_value))

End Function

Private Function normalize_folder_path(ByVal folder_path As String) As String

    folder_path = Trim$(folder_path)

    folder_path = Replace$(folder_path, "/", "\")

    Do While Len(folder_path) > 3 And Right$(folder_path, 1) = "\"
        folder_path = Left$(folder_path, Len(folder_path) - 1)
    Loop

    normalize_folder_path = folder_path

End Function

Private Function is_valid_folder_path(ByVal folder_path As String) As Boolean

    Dim invalid_char As Variant

    If Len(folder_path) < 3 Then Exit Function

    If Not (folder_path Like "[A-Za-z]:\*" Or _
        Left$(folder_path, 2) = "\\") Then Exit Function

    For Each invalid_char In Array("*", "?", """", "<", ">", "|")
        If InStr(1, folder_path, CStr(invalid_char), vbBinaryCompare) > 0 Then
            Exit Function
        End If
    Next invalid_char

    If InStr(3, folder_path, ":") > 0 Then Exit Function

    is_valid_folder_path = True

End Function

Private Sub ensure_folder_exists(ByVal folder_path As String)

    Dim file_system As Object

    Set file_system = CreateObject("Scripting.FileSystemObject")

    If file_system.FolderExists(folder_path) Then Exit Sub

    create_folder_tree file_system, folder_path

End Sub

Private Sub create_folder_tree( _
    ByVal file_system As Object, _
    ByVal folder_path As String)

    Dim parent_folder As String

    If file_system.FolderExists(folder_path) Then Exit Sub

    parent_folder = file_system.GetParentFolderName(folder_path)

    If Len(parent_folder) = 0 Then
        Err.Raise vbObjectError + 1000, _
            "CreateFolderTree", _
            "Cannot determine the parent folder: " & folder_path
    End If

    If Not file_system.FolderExists(parent_folder) Then
        create_folder_tree file_system, parent_folder
    End If

    file_system.CreateFolder folder_path

End Sub
```
