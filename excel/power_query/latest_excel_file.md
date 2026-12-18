# LATEST EXCEL FILE

- Read all files from the specified folder and its subfolders.
- Keep only .xls and .xlsx files.
- Check whether any matching files exist.
- Return an error if none exist.
- Otherwise, sort the files by creation date, newest first.
- Return the newest file's record.

```vb
(folder_path as text) as record =>
let
    all_files = Folder.Files(folder_path),

    excel_files = Table.SelectRows(
        all_files,
        each List.Contains({".xls", ".xlsx"}, Text.Lower([Extension]))
    ),

    most_recent =
        if Table.IsEmpty(excel_files) then
            error "No .xls or .xlsx files were found in the folder."
        else
            Table.Sort(
                excel_files,
                {{"Date created", Order.Descending}}
            ){0}
in
    most_recent
```
