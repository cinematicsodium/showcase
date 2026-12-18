# CREATE AUTOMATED EMAIL RULE

- Get the sender address.
- Check for existing sender rules.
- Collect and validate staff names.
- Select the destination folder.
- Confirm the rule settings.
- Create and save the rule.
- Offer to process existing Inbox messages.
- Report errors.

```vba
Option Explicit

Private Const title As String = "Automated Email Rule"
Private Const rule_prefix As String = "Staff Filter "

Public Sub create_automated_email_rule()

    Dim sender_address As String
    Dim names_input    As String
    Dim staff_names    As Variant
    Dim staff_count    As Long
    Dim rule_name      As String
    Dim rule_saved     As Boolean

    Dim staff_form  As frmStaffNames
    Dim inbox       As Outlook.Folder
    Dim destination As Outlook.Folder
    Dim rules       As Outlook.Rules
    Dim new_rule    As Outlook.Rule

    On Error GoTo error_handler

    sender_address = Trim$(InputBox( _
        "Enter the automated sender email address:", _
        title))

    If Len(sender_address) = 0 Then Exit Sub

    Set inbox = Application.Session.GetDefaultFolder(olFolderInbox)
    Set rules = inbox.Store.GetRules

    If Not confirm_existing_sender_rules(rules, sender_address) Then
        Exit Sub
    End If

    Set staff_form = New frmStaffNames

    staff_form.Show vbModal
    names_input = staff_form.Result

    Unload staff_form
    Set staff_form = Nothing

    If Len(names_input) = 0 Then Exit Sub

    If Not parse_staff_names(names_input, staff_names) Then
        MsgBox "Enter at least one valid staff name.", _
            vbExclamation, title
        Exit Sub
    End If

    staff_count = UBound(staff_names) - LBound(staff_names) + 1

    MsgBox "Select the destination folder for messages " & _
        "that do not contain a matching staff name.", _
        vbInformation, title

    Set destination = Application.Session.PickFolder

    If destination Is Nothing Then Exit Sub

    If destination.DefaultItemType <> olMailItem Then
        MsgBox "The destination must be a mail folder.", _
            vbExclamation, title
        Exit Sub
    End If

    If destination.EntryID = inbox.EntryID And _
        destination.StoreID = inbox.StoreID Then

        MsgBox "The destination cannot be your Inbox.", _
            vbExclamation, title
        Exit Sub
    End If

    If MsgBox( _
        "Sender:" & vbCrLf & _
        sender_address & vbCrLf & vbCrLf & _
        "Staff names registered: " & staff_count & _
        vbCrLf & vbCrLf & _
        "Move unmatched messages to:" & vbCrLf & _
        destination.FolderPath & vbCrLf & vbCrLf & _
        "Messages containing any registered staff name " & _
        "will be excluded from this rule." & _
        vbCrLf & vbCrLf & _
        "Create this Outlook rule?", _
        vbYesNo + vbQuestion + vbDefaultButton2, _
        title) <> vbYes Then

        Exit Sub
    End If

    rule_name = rule_prefix & Format$(Now, "yyyymmdd_hhnnss")

    Set new_rule = rules.Create(rule_name, olRuleReceive)

    With new_rule
        With .Conditions.From
            .Recipients.Add sender_address

            If Not .Recipients.ResolveAll Then
                Err.Raise vbObjectError + 1001, _
                    "create_automated_email_rule", _
                    "Outlook could not resolve sender:" & _
                    vbCrLf & sender_address
            End If

            .Enabled = True
        End With

        With .Exceptions.BodyOrSubject
            .Text = staff_names
            .Enabled = True
        End With

        With .Actions.MoveToFolder
            .Folder = destination
            .Enabled = True
        End With

        .Enabled = True
    End With

    rules.Save ShowProgress:=True
    rule_saved = True

    If MsgBox( _
        "The Outlook rule was created successfully." & _
        vbCrLf & vbCrLf & _
        "Rule:" & vbCrLf & rule_name & _
        vbCrLf & vbCrLf & _
        "Staff names: " & staff_count & _
        vbCrLf & vbCrLf & _
        "Apply this rule to existing Inbox messages?" & _
        vbCrLf & vbCrLf & _
        "YES - Process existing and future messages" & vbCrLf & _
        "NO - Process future messages only", _
        vbYesNo + vbQuestion + vbDefaultButton2, _
        title) = vbYes Then

        new_rule.Execute _
            ShowProgress:=True, _
            Folder:=inbox, _
            IncludeSubfolders:=False, _
            RuleExecuteOption:=olRuleExecuteAllMessages

        MsgBox "Rule execution completed successfully.", _
            vbInformation, title
    End If

    Exit Sub

error_handler:

    If rule_saved Then
        MsgBox "The rule was saved, but execution was " & _
            "interrupted or failed." & vbCrLf & vbCrLf & _
            "Some messages may already have been moved." & _
            vbCrLf & vbCrLf & _
            "Error " & Err.Number & ":" & vbCrLf & _
            Err.Description, _
            vbExclamation, title
    Else
        MsgBox "Rule setup failed." & vbCrLf & vbCrLf & _
            "Error " & Err.Number & ":" & vbCrLf & _
            Err.Description, _
            vbExclamation, title
    End If

    On Error Resume Next

    If Not staff_form Is Nothing Then
        Unload staff_form
        Set staff_form = Nothing
    End If

End Sub
```
