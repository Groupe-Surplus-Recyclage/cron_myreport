# 1. Paramètres
$storeRoot = "guillaume.clavier@groupesurplus.fr"
$supportEmail = "support@atemo-software.com"
$monEmail = "guillaume.clavier@groupesurplus.fr"
$smtpServer = "webmail.surplus-auto.com"

# Dossiers et Sujets attendus
$expectedInRoots = @("Copie COMMERCE", "Copie DOSSIER", "Copie PRODUCTION", "Copie PROGRAMME")
$prefixes = @("[SURPLUS AUTOS]", "[SURPLUS INDUSTRIE]", "[SURPLUS MOTO]")

$expectedByPrefix = @{
    "[SURPLUS AUTOS]"       = @("Copie COMMERCE","Copie PRODUCTION","Copie DOSSIER","Copie PROGRAMME")
    "[SURPLUS INDUSTRIE]"   = @("Copie COMMERCE","Copie PROGRAMME","Copie PRODUCTION","Copie DOSSIER")
    "[SURPLUS MOTO]"        = @("Copie COMMERCE","Copie PRODUCTION","Copie DOSSIER","Copie PROGRAMME")
}

# 2. Initialisation Outlook
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")

function Get-InboxFolder {
    param($namespace, $storeName)
    $root = $namespace.Folders | Where-Object { $_.Name -eq $storeName }
    return $root.Folders | Where-Object { $_.Name -match "^(Inbox|Bo.te de r.ception)$" }
}

function Get-SubFolder {
    param($parent, $path)
    $f = $parent
    foreach ($p in ($path -split '\\')) { if ($f) { $f = $f.Folders | Where-Object { $_.Name -eq $p } } }
    return $f
}

# 3. Analyse (Toujours sur les dernières 24h)
$now = Get-Date
$since = $now.AddDays(-1) # Plus de distinction pour le lundi
$filterDate = $since.ToString("g")
$inbox = Get-InboxFolder -namespace $ns -storeName $storeRoot

$reportLines = @()
$missingList = @()

# --- A. Scan des dossiers racines "Copie ...." ---
foreach ($rootName in $expectedInRoots) {
    $path = "Copie Atemo MyReport\$rootName"
    $folder = Get-SubFolder -parent $inbox -path $path
    $foundSubjects = @()
    
    if ($folder) {
        $items = $folder.Items.Restrict("[ReceivedTime] >= '$filterDate'")
        foreach ($item in $items) {
            if ($item.UnRead) { $item.UnRead = $false; $item.Save() }
            # On stocke les sujets uniques reçus (ex: [SURPLUS AUTOS] Copie COMMERCE)
            if ($foundSubjects -notcontains $item.Subject) { $foundSubjects += $item.Subject }
        }
    }
    $count = $foundSubjects.Count
    $reportLines += "<li>$rootName : <b>$count</b>/3 types de rapports re&ccedil;us</li>"
}

# --- B. Scan des dossiers [SURPLUS ...] ---
foreach ($prefix in $prefixes) {
    $path = "Copie Atemo MyReport\$prefix"
    $folder = Get-SubFolder -parent $inbox -path $path
    $receivedInFolder = @()

    if ($folder) {
        $items = $folder.Items.Restrict("[ReceivedTime] >= '$filterDate'")
        foreach ($item in $items) {
            if ($item.UnRead) { $item.UnRead = $false; $item.Save() }
            $receivedInFolder += $item.Subject
        }
    }

    # Vérification des 4 rapports précis par préfixe
    $count = 0
    foreach ($suffix in $expectedByPrefix[$prefix]) {
        $fullSubject = "$prefix $suffix"
        if ($receivedInFolder -contains $fullSubject) { 
            $count++ 
        } else { 
            $missingList += $fullSubject 
        }
    }
    $reportLines += "<li>$prefix : <b>$count</b>/4 re&ccedil;us</li>"
}

# 4. Construction du Mail
$dateStr = $now.ToString("dd/MM/yyyy")
$statusText = if ($missingList.Count -eq 0) { "<b style='color:green;'>Tous les rapports attendus ont &eacute;t&eacute; identifi&eacute;s.</b>" } else { "<b style='color:red;'>Certains rapports sont manquants.</b>" }

if ($missingList.Count -gt 0) {
    $draft = $outlook.CreateItem(0)
    $draft.To = $supportEmail
    $draft.Subject = "Alerte : Mails manquants copie Atemo"
    $draft.Body = "Bonjour,`n`nLes rapports suivants sont manquants :`n`n" + ($missingList -join "`n")
    $draft.Save()
    $draftAlert = "<p style='color:red;'><i>Un brouillon a &eacute;t&eacute; g&eacute;n&eacute;r&eacute; dans Outlook.</i></p>"
}

$htmlBody = @"
<html>
<body style='font-family: Calibri, sans-serif; font-size: 11pt;'>
    <p>Bonjour Guillaume,</p>
    <p>$statusText</p>
    <hr>
    <p><b>R&eacute;sum&eacute; de la v&eacute;rification (Sujets uniques sur 24h) :</b></p>
    <ul>$($reportLines -join "")</ul>
    $draftAlert
    <br>
    <p style='font-size: 9pt; color: gray;'>V&eacute;rification automatique : $dateStr</p>
</body>
</html>
"@

# 5. Envoi
Send-MailMessage -To $monEmail -From $storeRoot -Subject "Atemo Check : $(if($missingList.Count -eq 0){'OK'}else{'ALERTE'}) - $dateStr" -Body $htmlBody -SmtpServer $smtpServer -BodyAsHtml -Encoding "UTF8"