# Power Query

These two Power Query M functions work together to import the newest Excel workbook from a folder. They use the file's **creation date** to determine which workbook is newest.

1. Save [Latest Excel File](latest_excel_file.md) as a query named `fnGetLatestFile`. It searches the folder and its subfolders for `.xls` and `.xlsx` files and returns the newest file's record. It raises an error if no files match.
2. Save [Latest Workbook Import](latest_workbook_import.md) as a separate query. It calls `fnGetLatestFile`, reads the first sheet, promotes headers, and returns a sorted table.

Before you invoke the import function with a folder path, adapt the column mappings, data types, and group values to your source files.
