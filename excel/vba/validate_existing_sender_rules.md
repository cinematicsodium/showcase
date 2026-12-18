# VALIDATE EXISTING SENDER RULES

- Resolve the sender address.
- Check existing incoming email rules.
- Compare native and SMTP addresses.
- Identify unresolved sender addresses.
- Log matching rules.
- Show a maximum of three matching rules.
- Confirm potential rule conflicts.

```vba
Option Explicit

Private Const title As String = "Existing Outlook Rules"

Private Const pr_smtp_address As String = _
    "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

Private Const max_preview_rules As Long = 3

Public Function confirm_existing_sender_rules( _
    ByVal rules As Outlook.Rules, _
    ByVal sender_address As String) As Boolean

    Dim sender        As Outlook.Recipient
    Dim existing_rule As Outlook.Rule

    Dim sender_smtp           As String
    Dim sender_native_address As String
    Dim matching_rules        As String
    Dim rule_status           As String
    Dim rule_count            As Long
    Dim i                     As Long

    Set sender = Application.Session.CreateRecipient(sender_address)

    If Not sender.Resolve Then
        Err.Raise vbObjectError + 1002, _
            "confirm_existing_sender_rules", _
            "Outlook could not resolve sender: " & _
            sender_address
    End If

    sender_smtp = get_smtp_address(sender)
    sender_native_address = sender.Address

    Debug.Print String$(60, "-")
    Debug.Print "Sender rule check: " & sender_address
    Debug.Print "Checked: " & Now

    For i = 1 To rules.Count

        Set existing_rule = rules.Item(i)

        If existing_rule.RuleType = olRuleReceive Then

            If rule_may_match_sender( _
                existing_rule, _
                sender_address, _
                sender_smtp, _
                sender_native_address) Then

                rule_count = rule_count + 1

                If existing_rule.Enabled Then
                    rule_status = " [Enabled]"
                Else
                    rule_status = " [Disabled]"
                End If

                Debug.Print existing_rule.ExecutionOrder & ". " & _
                    existing_rule.Name & rule_status

                If rule_count <= max_preview_rules Then
                    matching_rules = matching_rules & _
                        vbCrLf & "- " & _
                        Left$(existing_rule.Name, 100) & rule_status
                End If

            End If

        End If

    Next i

    Debug.Print "Potentially matching rules: " & rule_count

    If rule_count = 0 Then
        confirm_existing_sender_rules = True
        Exit Function
    End If

    If rule_count > max_preview_rules Then
        matching_rules = matching_rules & vbCrLf & _
            "... and " & _
            (rule_count - max_preview_rules) & " more."
    End If

    confirm_existing_sender_rules = (MsgBox( _
        "Potential sender-rule conflicts found: " & rule_count & _
        vbCrLf & vbCrLf & _
        "Sender:" & vbCrLf & sender_address & _
        vbCrLf & matching_rules & vbCrLf & vbCrLf & _
        "Existing rules may still move messages that the " & _
        "new rule is intended to keep." & vbCrLf & vbCrLf & _
        "YES - Create another rule." & vbCrLf & _
        "NO - Cancel and review existing rules.", _
        vbYesNo + vbExclamation + vbDefaultButton2, _
        title) = vbYes)

End Function

Private Function rule_may_match_sender( _
    ByVal existing_rule As Outlook.Rule, _
    ByVal sender_address As String, _
    ByVal sender_smtp As String, _
    ByVal sender_native_address As String) As Boolean

    Dim recipient         As Outlook.Recipient
    Dim recipient_address As String
    Dim recipient_smtp    As String

    Dim address_part  As Variant
    Dim address_parts As Variant

    With existing_rule.Conditions.From

        If .Enabled Then

            For Each recipient In .Recipients

                If Not recipient.Resolved Then
                    rule_may_match_sender = True
                    Exit Function
                End If

                recipient_address = recipient.Address
                recipient_smtp = get_smtp_address(recipient)

                If Len(recipient_address) > 0 Then

                    If StrComp( _
                        recipient_address, _
                        sender_native_address, _
                        vbTextCompare) = 0 Then

                        rule_may_match_sender = True
                        Exit Function
                    End If

                End If

                If Len(recipient_smtp) > 0 Then

                    If StrComp( _
                        recipient_smtp, _
                        sender_address, _
                        vbTextCompare) = 0 Or _
                        StrComp( _
                        recipient_smtp, _
                        sender_smtp, _
                        vbTextCompare) = 0 Then

                        rule_may_match_sender = True
                        Exit Function
                    End If

                End If

            Next recipient

        End If

    End With

    With existing_rule.Conditions.SenderAddress

        If .Enabled Then

            address_parts = .Address

            If Not IsArray(address_parts) Then
                rule_may_match_sender = True
                Exit Function
            End If

            For Each address_part In address_parts

                If address_contains( _
                    sender_address, CStr(address_part)) Or _
                    address_contains( _
                    sender_smtp, CStr(address_part)) Then

                    rule_may_match_sender = True
                    Exit Function
                End If

            Next address_part

        End If

    End With

End Function

Private Function get_smtp_address( _
    ByVal recipient As Outlook.Recipient) As String

    Dim smtp_address As String

    On Error Resume Next

    smtp_address = recipient.PropertyAccessor.GetProperty( _
        pr_smtp_address)

    Err.Clear
    On Error GoTo 0

    If Len(smtp_address) = 0 Then
        smtp_address = recipient.Address
    End If

    get_smtp_address = Trim$(smtp_address)

End Function

Private Function address_contains( _
    ByVal email_address As String, _
    ByVal search_text As String) As Boolean

    If Len(search_text) = 0 Then Exit Function

    address_contains = _
        InStr(1, email_address, search_text, vbTextCompare) > 0

End Function

Public Sub test_sender_rule_matching()

    Const sender As String = "workday@example.com"

    Debug.Assert address_contains(sender, "workday@example.com")
    Debug.Assert address_contains(sender, "WORKDAY@EXAMPLE.COM")
    Debug.Assert address_contains(sender, "@example.com")
    Debug.Assert address_contains(sender, "workday")

    Debug.Assert Not address_contains(sender, "@other.com")
    Debug.Assert Not address_contains(sender, "payroll")
    Debug.Assert Not address_contains(sender, "")
    Debug.Assert Not address_contains("", "workday")

    MsgBox "All sender address comparison tests passed.", _
        vbInformation, title

End Sub
```
