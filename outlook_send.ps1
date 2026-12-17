param(
    [Parameter(Mandatory = $true)]
    [string]$PayloadPath
)

$ErrorActionPreference = "Stop"

$payload = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json
$outlook = New-Object -ComObject Outlook.Application
$sent = New-Object System.Collections.Generic.List[string]
$errors = New-Object System.Collections.Generic.List[object]

foreach ($item in $payload.items) {
    try {
        $mail = $outlook.CreateItem(0)
        $mail.To = [string]$item.email
        $mail.Subject = [string]$payload.subject
        $mail.Body = [string]$item.body
        if ($item.attachment -and (Test-Path -LiteralPath ([string]$item.attachment))) {
            [void]$mail.Attachments.Add([string]$item.attachment)
        }
        $mail.Send()
        $sent.Add([string]$item.name)
    }
    catch {
        $errors.Add([pscustomobject]@{
            name = [string]$item.name
            email = [string]$item.email
            error = $_.Exception.Message
        })
    }
}

[pscustomobject]@{
    sent = $sent
    errors = $errors
} | ConvertTo-Json -Depth 5 -Compress
