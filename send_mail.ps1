param(
    [string]$Subject,
    [string]$Body,
    [string]$Attachment
)

# --- CONFIGURATION SMTP ---
$SmtpServer = "webmail.surplus-auto.com"
$SmtpPort   = 25
$From       = "robot-ftp@koena.fr"
$To         = "guillaume.clavier@groupesurplus.fr"

$Username   = "mail2@lnh.local"
$Password   = "mail1234"

try {
    $SecPassword = ConvertTo-SecureString $Password -AsPlainText -Force
    $Credential = New-Object System.Management.Automation.PSCredential($Username, $SecPassword)

    $mailParams = @{
        SmtpServer  = $SmtpServer
        Port        = $SmtpPort
        From        = $From
        To          = $To
        Subject     = $Subject
        Body        = $Body
        Credential  = $Credential
        UseSsl      = $false
        BodyAsHtml  = $true    # <--- PERMET LA COULEUR (HTML)
        ErrorAction = "Stop"
    }

    if ($Attachment -and (Test-Path $Attachment)) {
        $mailParams.Attachments = $Attachment
    }

    Send-MailMessage @mailParams
    Write-Host "Mail envoyé avec succès."
}
catch {
    Write-Error "Echec : $($_.Exception.Message)"
    exit 1
}