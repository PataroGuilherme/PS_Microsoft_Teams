Connect-ExchangeOnline

$user = "user@domain"

Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited |
    Get-MailboxPermission |
    Where-Object {
        $_.User -eq $user -and
        $_.AccessRights -contains "FullAccess" -and
        -not $_.IsInherited
    } |
    Select-Object Identity, User, AccessRights
