param([string]$To,[string]$Subject,[string]$Body,[string]$Attachment)
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
$ErrorActionPreference='Stop'
try { $outlook=New-Object -ComObject Outlook.Application } catch { Write-Error 'Не удалось запустить Outlook через COM. Нужен классический Outlook из Microsoft 365/Office (новый Outlook for Windows не поддерживается).'; exit 1 }
$mail=$outlook.CreateItem(0)
$mail.To=$To;$mail.Subject=$Subject;$mail.Body=$Body
if(Test-Path $Attachment){$null=$mail.Attachments.Add((Resolve-Path $Attachment).Path)}
# Display first: user must press Send in Outlook. Never silently send from script.
$mail.Display()
Write-Output 'OPENED'
