# VBA

## Excel workbook backup

[Workbook Backup](workbook_backup.md) saves a copy of the workbook with a monthly filename. Set the workbook's `backup.folder_path` named range to a cell containing the destination path. The macro creates missing folders.

## Outlook email rules

[Create Automated Email Rule](create_automated_email_rule.md) prompts for a sender, staff names, and a destination folder. It saves the rule after confirmation and offers to apply it to existing Inbox messages.

The macro uses two helper functions in the same Outlook VBA project.

- [Validate Existing Sender Rules](validate_existing_sender_rules.md) checks incoming rules for potential conflicts and asks whether to continue.
- [Validate Staff Names](validate_staff_names.md) splits names at line breaks or semicolons, trims spaces, and discards blank entries.

The example also expects a `frmStaffNames` user form with a `Result` property that returns the entered text. The form is not included.
