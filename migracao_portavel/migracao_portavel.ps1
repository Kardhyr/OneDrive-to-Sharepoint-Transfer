# =====================================================
#  Copia de pasta SharePoint/OneDrive - Reconciliacao Segura
#  Versao portavel com configuracao via .env
# =====================================================
#requires -Version 7.0
Import-Module PnP.PowerShell -Force -ErrorAction Stop

function Load-DotEnv {
    param([string]$Path)

    if (!(Test-Path $Path)) {
        throw "Arquivo .env nao encontrado em: $Path"
    }

    Get-Content -Path $Path -Encoding UTF8 | ForEach-Object {
        $line = $_.Trim()
        if ([string]::IsNullOrWhiteSpace($line)) { return }
        if ($line.StartsWith("#")) { return }

        $pair = $line -split "=", 2
        if ($pair.Count -ne 2) { return }

        $key = $pair[0].Trim()
        $value = $pair[1].Trim()

        if (
            ($value.StartsWith('"') -and $value.EndsWith('"')) -or
            ($value.StartsWith("'") -and $value.EndsWith("'"))
        ) {
            $value = $value.Substring(1, $value.Length - 2)
        }

        if (-not [string]::IsNullOrWhiteSpace($key)) {
            Set-Item -Path "Env:$key" -Value $value
        }
    }
}

function Get-Setting {
    param(
        [string]$Name,
        [string]$Default = $null,
        [switch]$Required
    )

    $item = Get-Item -Path "Env:$Name" -ErrorAction SilentlyContinue
    $value = if ($null -eq $item) { $null } else { $item.Value }

    if ([string]::IsNullOrWhiteSpace($value)) {
        $value = $Default
    }

    if ($Required -and [string]::IsNullOrWhiteSpace($value)) {
        throw "Variavel obrigatoria ausente no .env: $Name"
    }

    return $value
}

# ==================== CONFIGURACOES ====================
$projectDir            = Split-Path -Parent $PSCommandPath
$envPath               = Join-Path $projectDir ".env"
$artifactsDir          = Join-Path $projectDir "artifacts"

Load-DotEnv -Path $envPath

$clientId              = Get-Setting -Name "PNP_CLIENT_ID" -Required
$sourceUrl             = Get-Setting -Name "SOURCE_URL" -Required
$targetUrl             = Get-Setting -Name "TARGET_URL" -Required
$targetLibrary         = Get-Setting -Name "TARGET_LIBRARY" -Default "Documentos Compartilhados"
$sourceSitePrefix      = Get-Setting -Name "SOURCE_SITE_PREFIX" -Required
$sourceFolder          = Get-Setting -Name "SOURCE_FOLDER" -Default "Documents"
$targetFolder          = Get-Setting -Name "TARGET_FOLDER" -Default "Documentos Compartilhados"
$fallbackUserEmail     = Get-Setting -Name "FALLBACK_USER_EMAIL" -Required
$maxRetries            = [int](Get-Setting -Name "MAX_RETRIES" -Default "3")
$retryDelaySeconds     = [int](Get-Setting -Name "RETRY_DELAY_SECONDS" -Default "20")
$maxParallel           = [int](Get-Setting -Name "MAX_PARALLEL" -Default "1")
$dateToleranceSeconds  = [int](Get-Setting -Name "DATE_TOLERANCE_SECONDS" -Default "5")
$snapshotMaxAgeDays    = [int](Get-Setting -Name "SNAPSHOT_MAX_AGE_DAYS" -Default "30")
$script:timeoutCount   = 0

$targetSitePrefix = ([Uri]$targetUrl).AbsolutePath.TrimEnd("/")
$targetSitePrefixEscaped = [regex]::Escape($targetSitePrefix)

$logPath               = Join-Path $artifactsDir "OneDrive_Copia_Log.csv"
$statePath             = Join-Path $artifactsDir "OneDrive_Copia_Estado.csv"
$diffPath              = Join-Path $artifactsDir "OneDrive_Copia_Divergencias.csv"
$snapshotInfoPath      = Join-Path $artifactsDir "OneDrive_Copia_Snapshot.json"
$sourceSnapshotPath    = Join-Path $artifactsDir "OneDrive_Copia_Origem_Snapshot.csv"
$targetSnapshotPath    = Join-Path $artifactsDir "OneDrive_Copia_Destino_Snapshot.csv"
$tempDir               = Join-Path $artifactsDir "temp"

function Get-LocalTimestamp {
    return (Get-Date).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
}

function Write-Log {
    param(
        [string]$Type,
        [string]$Item,
        [string]$Status,
        [string]$Details,
        [double]$Duration = 0
    )
    "$(Get-LocalTimestamp);$Type;$Item;$Status;$Details;$Duration" | Out-File -FilePath $logPath -Append -Encoding UTF8
}

function Get-PnPFolderParts {
    param([string]$FullPath)
    $parts = $FullPath -split "/", 2
    if ($parts.Count -eq 1) { return @{ Library = $parts[0]; Folder = "" } }
    return @{ Library = $parts[0]; Folder = $parts[1] }
}

function Initialize-TargetFolderPath {
    param([string]$FullPath)

    $parts = Get-PnPFolderParts -FullPath $FullPath
    $library = $parts.Library
    if ([string]::IsNullOrWhiteSpace($parts.Folder)) { return }

    $current = ""
    foreach ($segment in ($parts.Folder -split "/")) {
        if ([string]::IsNullOrWhiteSpace($segment)) { continue }
        $parentPath = if ([string]::IsNullOrWhiteSpace($current)) { $library } else { "$library/$current" }
        try {
            Add-PnPFolder -Name $segment -Folder $parentPath -Connection $targetConn -ErrorAction Stop | Out-Null
        }
        catch {
            if ($_.Exception.Message -notmatch "ja existe|already exists") { throw }
        }
        $current = if ([string]::IsNullOrWhiteSpace($current)) { $segment } else { "$current/$segment" }
    }
}

function Initialize-Files {
    if (!(Test-Path $artifactsDir)) { New-Item -ItemType Directory -Path $artifactsDir -Force | Out-Null }
    if (!(Test-Path $tempDir)) { New-Item -ItemType Directory -Path $tempDir -Force | Out-Null }
    if (!(Test-Path $logPath)) { "Timestamp;Tipo;Item;Status;Detalhes;TempoSegundos" | Out-File -FilePath $logPath -Encoding UTF8 }
    if (!(Test-Path $diffPath)) { "Timestamp;Arquivo;Chave;Motivo;Origem;Destino" | Out-File -FilePath $diffPath -Encoding UTF8 }
    if (!(Test-Path $statePath)) {
        "Key;ServerRelativeUrl;RelativePath;TargetFolderUrl;Name;Status;Attempts;LastError;LastUpdated" | Out-File -FilePath $statePath -Encoding UTF8
    }
}

$userCache = @{}
function Resolve-TargetUser {
    param([string]$Email)
    if ([string]::IsNullOrWhiteSpace($Email)) { return $null }
    $k = $Email.ToLowerInvariant()
    if ($userCache.ContainsKey($k)) { return $userCache[$k] }
    try {
        $user = Get-PnPUser -Connection $targetConn | Where-Object { $_.Email -eq $Email } | Select-Object -First 1
        if (-not $user) {
            $user = New-PnPUser -LoginName "i:0#.f|membership|$Email" -Connection $targetConn -ErrorAction Stop
        }
        $loginName = if ([string]::IsNullOrWhiteSpace($user.LoginName)) { "i:0#.f|membership|$Email" } else { $user.LoginName }
        $userCache[$k] = $loginName
        return $loginName
    }
    catch {
        $userCache[$k] = $null
        return $null
    }
}

function Get-FieldUserEmail {
    param($UserField)
    if ($null -eq $UserField) { return $null }
    if ($UserField -is [array] -and $UserField.Count -gt 0) {
        $first = $UserField[0]
        if ($first.PSObject.Properties.Name -contains "Email") { return $first.Email }
    }
    elseif ($UserField.PSObject.Properties.Name -contains "Email") {
        return $UserField.Email
    }
    return $null
}

function Test-DateClose {
    param($A, $B, [int]$Tolerance)
    if ($null -eq $A -or $null -eq $B) { return $false }
    return [math]::Abs((([datetime]$A) - ([datetime]$B)).TotalSeconds) -le $Tolerance
}

function Get-RetryDelay {
    param([int]$Attempt, [string]$ErrorMessage)
    if ($ErrorMessage -match "429|503|throttl") {
        return [Math]::Min(300, $retryDelaySeconds * [Math]::Pow(2, ($Attempt - 1)))
    }
    return $retryDelaySeconds
}

function Get-ObjectPropertyValue {
    param($Object, [string]$PropertyName, $Default = $null)
    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$PropertyName]
    if ($null -eq $property) { return $Default }
    return $property.Value
}

function Invoke-PnPOperation {
    param(
        [scriptblock]$Operation,
        [string]$Context,
        [switch]$AllowFail
    )

    $attempt = 0
    do {
        $attempt++
        try {
            return [pscustomobject]@{
                Success  = $true
                Value    = (& $Operation)
                Error    = ""
                TimedOut = $false
            }
        }
        catch {
            $msg = $_.Exception.Message
            $isTimeout = ($msg -match "HttpClient.Timeout|timed out|The request was canceled|A task was canceled")

            if ($isTimeout) {
                $script:timeoutCount++
                Write-Host "  [TIMEOUT] $Context (tentativa $attempt/$maxRetries)" -ForegroundColor DarkYellow
                Write-Log -Type "Timeout" -Item $Context -Status "Erro" -Details $msg -Duration 0
            }

            if ($attempt -ge $maxRetries) {
                if ($AllowFail) {
                    Write-Host "  [WARN] Falha definitiva em: $Context" -ForegroundColor Yellow
                    return [pscustomobject]@{
                        Success  = $false
                        Value    = $null
                        Error    = $msg
                        TimedOut = $isTimeout
                    }
                }
                throw
            }

            Start-Sleep -Seconds (Get-RetryDelay -Attempt $attempt -ErrorMessage $msg)
        }
    } while ($true)
}

function Get-SourceInventory {
    $result = @{}
    $fileCount = 0

    function Walk-Source {
        param([string]$CurrentFolder, [string]$RelativeFolder)
        Write-Host "  [INV] Escaneando: $CurrentFolder" -ForegroundColor Gray
        $foldersResult = Invoke-PnPOperation -Context "Listar pastas origem: $CurrentFolder" -AllowFail -Operation {
            Get-PnPFolderItem -FolderSiteRelativeUrl $CurrentFolder -ItemType Folder -Connection $sourceConn -ErrorAction Stop
        }
        if (-not $foldersResult.Success) { return }
        $folders = $foldersResult.Value

        $filesResult = Invoke-PnPOperation -Context "Listar arquivos origem: $CurrentFolder" -AllowFail -Operation {
            Get-PnPFolderItem -FolderSiteRelativeUrl $CurrentFolder -ItemType File -Connection $sourceConn -ErrorAction Stop
        }
        if (-not $filesResult.Success) { return }
        $files = $filesResult.Value

        foreach ($file in $files) {
            $fileCount++
            if ($fileCount % 50 -eq 0) { Write-Host "  [INV] Processados: $fileCount arquivos" -ForegroundColor Yellow }

            $listItemResult = Invoke-PnPOperation -Context "Ler metadados origem: $($file.ServerRelativeUrl)" -AllowFail -Operation {
                Get-PnPFile -Url $file.ServerRelativeUrl -AsListItem -Connection $sourceConn -ErrorAction Stop
            }
            $listItem = $listItemResult.Value

            $relPath = if ([string]::IsNullOrWhiteSpace($RelativeFolder)) { $file.Name } else { "$RelativeFolder/$($file.Name)" }
            $targetFolderUrl = if ([string]::IsNullOrWhiteSpace($RelativeFolder)) { $targetFolder } else { "$targetFolder/$RelativeFolder" }

            $size = if ($listItem) { $listItem.FieldValues.File_x0020_Size } else { Get-ObjectPropertyValue -Object $file -PropertyName "Length" -Default 0 }
            $created = if ($listItem) { $listItem.FieldValues.Created } else { Get-ObjectPropertyValue -Object $file -PropertyName "TimeCreated" }
            $modified = if ($listItem) { $listItem.FieldValues.Modified } else { Get-ObjectPropertyValue -Object $file -PropertyName "TimeLastModified" }
            $authorEmail = if ($listItem) { Get-FieldUserEmail -UserField $listItem.FieldValues.Author } else { $null }
            $editorEmail = if ($listItem) { Get-FieldUserEmail -UserField $listItem.FieldValues.Editor } else { $null }

            $result[$relPath.ToLowerInvariant()] = [pscustomobject]@{
                Key               = $relPath.ToLowerInvariant()
                RelativePath      = $relPath
                Name              = $file.Name
                Extension         = [System.IO.Path]::GetExtension($file.Name)
                ServerRelativeUrl = $file.ServerRelativeUrl
                TargetFolderUrl   = $targetFolderUrl
                Size              = $size
                Created           = $created
                Modified          = $modified
                AuthorEmail       = $authorEmail
                EditorEmail       = $editorEmail
            }
        }

        foreach ($folder in $folders) {
            if ($folder.Name -in @("Forms", "Attachments", "_t", "_w")) { continue }
            $nextSource = ($folder.ServerRelativeUrl -replace "^$sourceSitePrefix", "").TrimStart("/")
            $nextRelative = if ([string]::IsNullOrWhiteSpace($RelativeFolder)) { $folder.Name } else { "$RelativeFolder/$($folder.Name)" }
            Walk-Source -CurrentFolder $nextSource -RelativeFolder $nextRelative
        }
    }

    Walk-Source -CurrentFolder $sourceFolder -RelativeFolder ""
    Write-Host "  [INV] ORIGEM: Total $fileCount arquivos mapeados" -ForegroundColor Green
    return $result
}

function Get-DestinationInventory {
    $result = @{}
    $fileCount = 0

    function Walk-Destination {
        param([string]$CurrentFolder, [string]$RelativeFolder)
        Write-Host "  [VER] Escaneando: $CurrentFolder" -ForegroundColor Gray
        $foldersResult = Invoke-PnPOperation -Context "Listar pastas destino: $CurrentFolder" -AllowFail -Operation {
            Get-PnPFolderItem -FolderSiteRelativeUrl $CurrentFolder -ItemType Folder -Connection $targetConn -ErrorAction Stop
        }
        if (-not $foldersResult.Success) { return }
        $folders = $foldersResult.Value

        $filesResult = Invoke-PnPOperation -Context "Listar arquivos destino: $CurrentFolder" -AllowFail -Operation {
            Get-PnPFolderItem -FolderSiteRelativeUrl $CurrentFolder -ItemType File -Connection $targetConn -ErrorAction Stop
        }
        if (-not $filesResult.Success) { return }
        $files = $filesResult.Value

        foreach ($file in $files) {
            $fileCount++
            if ($fileCount % 50 -eq 0) { Write-Host "  [VER] Processados: $fileCount arquivos" -ForegroundColor Yellow }

            $listItemResult = Invoke-PnPOperation -Context "Ler metadados destino: $($file.ServerRelativeUrl)" -AllowFail -Operation {
                Get-PnPFile -Url $file.ServerRelativeUrl -AsListItem -Connection $targetConn -ErrorAction Stop
            }
            $listItem = $listItemResult.Value

            $relPath = if ([string]::IsNullOrWhiteSpace($RelativeFolder)) { $file.Name } else { "$RelativeFolder/$($file.Name)" }

            $size = if ($listItem) { $listItem.FieldValues.File_x0020_Size } else { Get-ObjectPropertyValue -Object $file -PropertyName "Length" -Default 0 }
            $created = if ($listItem) { $listItem.FieldValues.Created } else { Get-ObjectPropertyValue -Object $file -PropertyName "TimeCreated" }
            $modified = if ($listItem) { $listItem.FieldValues.Modified } else { Get-ObjectPropertyValue -Object $file -PropertyName "TimeLastModified" }
            $authorEmail = if ($listItem) { Get-FieldUserEmail -UserField $listItem.FieldValues.Author } else { $null }
            $editorEmail = if ($listItem) { Get-FieldUserEmail -UserField $listItem.FieldValues.Editor } else { $null }

            $result[$relPath.ToLowerInvariant()] = [pscustomobject]@{
                Key         = $relPath.ToLowerInvariant()
                RelativePath= $relPath
                Name        = $file.Name
                Size        = $size
                Created     = $created
                Modified    = $modified
                AuthorEmail = $authorEmail
                EditorEmail = $editorEmail
            }
        }

        foreach ($folder in $folders) {
            if ($folder.Name -in @("Forms", "Attachments", "_t", "_w")) { continue }
            $nextRelative = if ([string]::IsNullOrWhiteSpace($RelativeFolder)) { $folder.Name } else { "$RelativeFolder/$($folder.Name)" }
            $nextFolder = ($folder.ServerRelativeUrl -replace "^$targetSitePrefixEscaped/?", "").TrimStart("/")
            Walk-Destination -CurrentFolder $nextFolder -RelativeFolder $nextRelative
        }
    }

    Walk-Destination -CurrentFolder $targetFolder -RelativeFolder ""
    Write-Host "  [VER] DESTINO: Total $fileCount arquivos mapeados" -ForegroundColor Green
    return $result
}

function Load-State {
    $state = @{}
    if (Test-Path $statePath) {
        Import-Csv -Path $statePath -Delimiter ";" | ForEach-Object {
            $state[$_.Key] = $_
        }
    }
    return $state
}

function Save-State {
    param([hashtable]$State)
    $tmp = "$statePath.tmp"
    $State.Values |
        Sort-Object Key |
        Export-Csv -Path $tmp -Delimiter ";" -NoTypeInformation -Encoding UTF8
    Move-Item -Path $tmp -Destination $statePath -Force
}

function Save-InventorySnapshot {
    param(
        [hashtable]$Inventory,
        [string]$Path
    )

    $tmp = "$Path.tmp"
    $Inventory.Values |
        Sort-Object Key |
        Export-Csv -Path $tmp -Delimiter ";" -NoTypeInformation -Encoding UTF8
    Move-Item -Path $tmp -Destination $Path -Force
}

function Load-InventorySnapshot {
    param([string]$Path)

    $inventory = @{}
    if (!(Test-Path $Path)) { return $inventory }

    Import-Csv -Path $Path -Delimiter ";" | ForEach-Object {
        $inventory[$_.Key] = $_
    }

    return $inventory
}

function Save-SnapshotInfo {
    param(
        [datetime]$TakenAt,
        [string]$Mode,
        [string]$Reason
    )

    $payload = [pscustomobject]@{
        TakenAt             = $TakenAt.ToString("o")
        Mode                = $Mode
        Reason              = $Reason
        SourceSnapshotPath  = $sourceSnapshotPath
        TargetSnapshotPath  = $targetSnapshotPath
        StatePath           = $statePath
    }

    $payload | ConvertTo-Json -Depth 5 | Out-File -FilePath $snapshotInfoPath -Encoding UTF8
}

function Get-SnapshotInfo {
    if (!(Test-Path $snapshotInfoPath)) { return $null }
    try {
        return Get-Content -Path $snapshotInfoPath -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    catch {
        return $null
    }
}

function Test-SnapshotFresh {
    param($SnapshotInfo)

    if ($null -eq $SnapshotInfo -or [string]::IsNullOrWhiteSpace($SnapshotInfo.TakenAt)) { return $false }
    try {
        $takenAt = [datetime]::Parse($SnapshotInfo.TakenAt)
        return ((Get-Date) - $takenAt).TotalDays -le $snapshotMaxAgeDays
    }
    catch {
        return $false
    }
}

function Read-ContinueChoice {
    param([string]$Prompt)

    $answer = Read-Host $Prompt
    if ([string]::IsNullOrWhiteSpace($answer)) { return $false }
    return $answer.Trim().ToLowerInvariant() -in @("s", "sim", "y", "yes")
}

function Set-StateItem {
    param(
        [hashtable]$State,
        [string]$Key,
        [pscustomobject]$SourceFile,
        [string]$Status,
        [int]$Attempts,
        [string]$LastError
    )

    $State[$Key] = [pscustomobject]@{
        Key               = $Key
        ServerRelativeUrl = $SourceFile.ServerRelativeUrl
        RelativePath      = $SourceFile.RelativePath
        TargetFolderUrl   = $SourceFile.TargetFolderUrl
        Name              = $SourceFile.Name
        Status            = $Status
        Attempts          = $Attempts
        LastError         = $LastError
        LastUpdated       = Get-LocalTimestamp
    }
}

function Compare-Items {
    param([pscustomobject]$SourceItem, [pscustomobject]$TargetItem)

    if ($null -eq $TargetItem) { return "Arquivo ausente no destino" }
    if ($SourceItem.Size -ne $TargetItem.Size) { return "Tamanho divergente" }
    if (-not (Test-DateClose -A $SourceItem.Created -B $TargetItem.Created -Tolerance $dateToleranceSeconds)) { return "Created divergente" }
    if (-not (Test-DateClose -A $SourceItem.Modified -B $TargetItem.Modified -Tolerance $dateToleranceSeconds)) { return "Modified divergente" }
    if (-not [string]::IsNullOrWhiteSpace($SourceItem.AuthorEmail)) {
        if ([string]::IsNullOrWhiteSpace($TargetItem.AuthorEmail) -or $SourceItem.AuthorEmail.ToLowerInvariant() -ne $TargetItem.AuthorEmail.ToLowerInvariant()) {
            return "Author divergente"
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($SourceItem.EditorEmail)) {
        if ([string]::IsNullOrWhiteSpace($TargetItem.EditorEmail) -or $SourceItem.EditorEmail.ToLowerInvariant() -ne $TargetItem.EditorEmail.ToLowerInvariant()) {
            return "Editor divergente"
        }
    }
    return $null
}

function Process-OneFile {
    param([pscustomobject]$SourceFile)

    $attempt = 0
    $success = $false
    $start = Get-Date

    do {
        $attempt++
        $ext = [System.IO.Path]::GetExtension($SourceFile.Name)
        $safeLocalName = ([guid]::NewGuid().ToString("N")) + $ext
        $tempFile = Join-Path $tempDir $safeLocalName

        try {
            if (!(Test-Path $tempDir)) { New-Item -ItemType Directory -Path $tempDir -Force | Out-Null }

            Get-PnPFile -Url $SourceFile.ServerRelativeUrl -Path $tempDir -FileName $safeLocalName -AsFile -Force -Connection $sourceConn -ErrorAction Stop
            if (!(Test-Path $tempFile)) { throw "Download nao gerou arquivo local esperado: $tempFile" }

            Initialize-TargetFolderPath -FullPath $SourceFile.TargetFolderUrl
            $uploadedFile = Add-PnPFile -Path $tempFile -Folder $SourceFile.TargetFolderUrl -NewFileName $SourceFile.Name -Connection $targetConn -ErrorAction Stop
            Get-PnPProperty -ClientObject $uploadedFile -Property ListItemAllFields -Connection $targetConn | Out-Null
            $newItemId = $uploadedFile.ListItemAllFields.Id

            $authorLogin = Resolve-TargetUser -Email $SourceFile.AuthorEmail
            $editorLogin = Resolve-TargetUser -Email $SourceFile.EditorEmail
            if (-not $authorLogin) { $authorLogin = $fallbackUserLogin }
            if (-not $editorLogin) { $editorLogin = $fallbackUserLogin }

            $metadata = @{
                "Created"  = $SourceFile.Created
                "Modified" = $SourceFile.Modified
                "Author"   = $authorLogin
                "Editor"   = $editorLogin
            }

            Set-PnPListItem -List $targetLibrary -Identity $newItemId -Values $metadata -UpdateType UpdateOverwriteVersion -Connection $targetConn -ErrorAction Stop | Out-Null
            $success = $true
        }
        catch {
            $msg = $_.Exception.Message
            if ($attempt -ge $maxRetries) { throw }
            Start-Sleep -Seconds (Get-RetryDelay -Attempt $attempt -ErrorMessage $msg)
        }
        finally {
            if (Test-Path $tempFile) { Remove-Item $tempFile -Force -ErrorAction SilentlyContinue }
        }
    } while (-not $success -and $attempt -lt $maxRetries)

    return [math]::Round(((Get-Date) - $start).TotalSeconds, 2)
}

Initialize-Files

$snapshotInfo = Get-SnapshotInfo
$snapshotFresh = Test-SnapshotFresh -SnapshotInfo $snapshotInfo

if ($null -ne $snapshotInfo) {
    $snapshotAgeDays = 0
    try {
        $snapshotAgeDays = [math]::Round(((Get-Date) - ([datetime]::Parse($snapshotInfo.TakenAt))).TotalDays, 1)
    }
    catch {
        $snapshotAgeDays = -1
    }

    if ($snapshotFresh) {
        Write-Host "Snapshot atual tem $snapshotAgeDays dias. Voce pode reaproveita-lo ou refazer a varredura." -ForegroundColor Yellow
    }
    else {
        Write-Host "Snapshot expirado ou invalido (idade: $snapshotAgeDays dias). Nova varredura sera executada para garantir consistencia." -ForegroundColor DarkYellow
    }
}

Write-Host "Conectando ao OneDrive de origem..." -ForegroundColor Cyan
$sourceConn = Connect-PnPOnline -Url $sourceUrl -ClientId $clientId -Interactive -ReturnConnection

Write-Host "Conectando ao site de destino..." -ForegroundColor Cyan
$targetConn = Connect-PnPOnline -Url $targetUrl -ClientId $clientId -Interactive -ReturnConnection

Initialize-TargetFolderPath -FullPath $targetFolder
$fallbackUserLogin = Resolve-TargetUser -Email $fallbackUserEmail
if (-not $fallbackUserLogin) {
    throw "Nao foi possivel resolver o usuario fallback '$fallbackUserEmail' no destino."
}

$state = Load-State
$globalStart = Get-Date

Write-Host "`n=== INICIANDO RECONCILIACAO SEGURA ===" -ForegroundColor Cyan
Write-Host "Origem  -> $sourceFolder" -ForegroundColor Yellow
Write-Host "Destino -> $targetFolder" -ForegroundColor Yellow
Write-Host "Paralelismo ativo: $maxParallel (recomendado para metadados: 1)" -ForegroundColor Yellow

$continueProcess = $true
$firstRun = $true

while ($continueProcess) {
    $needRescan = $true
    if (-not $firstRun -and $snapshotFresh -and (Test-Path $sourceSnapshotPath) -and (Test-Path $targetSnapshotPath)) {
        $needRescan = -not (Read-ContinueChoice -Prompt "Snapshot valido encontrado. Deseja revarrer origem e destino? (S/n)")
    }
    elseif ($snapshotFresh -and (Test-Path $sourceSnapshotPath) -and (Test-Path $targetSnapshotPath) -and $firstRun) {
        $needRescan = -not (Read-ContinueChoice -Prompt "Snapshot valido encontrado. Deseja reaproveita-lo e continuar o processamento? (S/n)")
    }

    if (-not $snapshotFresh -or $needRescan -or !(Test-Path $sourceSnapshotPath) -or !(Test-Path $targetSnapshotPath)) {
        if (-not $snapshotFresh -and (Test-Path $snapshotInfoPath)) {
            Write-Host "Snapshot com mais de $snapshotMaxAgeDays dias foi expurgado logicamente; executando nova varredura agora." -ForegroundColor DarkYellow
        }

        Write-Host "`n--- Varredura da origem e destino ---" -ForegroundColor Cyan
        $sourceInventory = Get-SourceInventory
        $targetInventory = Get-DestinationInventory
        Save-InventorySnapshot -Inventory $sourceInventory -Path $sourceSnapshotPath
        Save-InventorySnapshot -Inventory $targetInventory -Path $targetSnapshotPath
        Save-SnapshotInfo -TakenAt (Get-Date) -Mode "scan" -Reason (if ($snapshotFresh) { "refresh requested" } else { "expired or missing snapshot" })
        $snapshotInfo = Get-SnapshotInfo
        $snapshotFresh = $true
    }
    else {
        Write-Host "`n--- Reutilizando snapshot salvo para continuar o processamento ---" -ForegroundColor Cyan
        $sourceInventory = Load-InventorySnapshot -Path $sourceSnapshotPath
        $targetInventory = Load-InventorySnapshot -Path $targetSnapshotPath
    }

    $pending = @()
    foreach ($kv in $sourceInventory.GetEnumerator()) {
        $key = $kv.Key
        $src = $kv.Value
        $tgt = $null
        if ($targetInventory.ContainsKey($key)) { $tgt = $targetInventory[$key] }

        $reason = Compare-Items -SourceItem $src -TargetItem $tgt
        if ($null -eq $reason) {
            $attempts = 0
            if ($state.ContainsKey($key)) { $attempts = [int]$state[$key].Attempts }
            Set-StateItem -State $state -Key $key -SourceFile $src -Status "done" -Attempts $attempts -LastError ""
        }
        else {
            $attempts = 0
            if ($state.ContainsKey($key)) { $attempts = [int]$state[$key].Attempts }
            Set-StateItem -State $state -Key $key -SourceFile $src -Status "pending" -Attempts $attempts -LastError $reason
            $pending += [pscustomobject]@{ Source = $src; Reason = $reason }
            "$(Get-LocalTimestamp);$($src.Name);$key;$reason;$($src.ServerRelativeUrl);$($src.TargetFolderUrl)" | Out-File -FilePath $diffPath -Append -Encoding UTF8
        }
    }

    Save-State -State $state
    Write-Host "Pendentes no ciclo: $($pending.Count)" -ForegroundColor Yellow

    foreach ($item in $pending) {
        $src = $item.Source
        $key = $src.Key
        $attempts = [int]$state[$key].Attempts

        Set-StateItem -State $state -Key $key -SourceFile $src -Status "processing" -Attempts $attempts -LastError ""
        Save-State -State $state

        try {
            $duration = Process-OneFile -SourceFile $src
            Set-StateItem -State $state -Key $key -SourceFile $src -Status "done" -Attempts ($attempts + 1) -LastError ""
            Write-Log -Type "Arquivo" -Item $src.Name -Status "Sucesso" -Details "Copiado + metadados" -Duration $duration
            Write-Host "  + $($src.RelativePath)" -ForegroundColor Green
        }
        catch {
            $err = $_.Exception.Message
            Set-StateItem -State $state -Key $key -SourceFile $src -Status "failed" -Attempts ($attempts + 1) -LastError $err
            Write-Log -Type "Arquivo" -Item $src.Name -Status "Erro" -Details $err -Duration 0
            Write-Host "  - $($src.RelativePath) -> $err" -ForegroundColor Red
        }

        Save-State -State $state
    }

    Save-SnapshotInfo -TakenAt (Get-Date) -Mode "process" -Reason "processing completed"

    $continueProcess = Read-ContinueChoice -Prompt "Deseja executar uma nova varredura para verificar se houve mudancas? (S/n)"
    $firstRun = $false
    if ($continueProcess) {
        $snapshotFresh = $false
    }
}

$globalEnd = Get-Date
$totalHours = [math]::Round(($globalEnd - $globalStart).TotalHours, 2)
Write-Host "`n=== PROCESSO FINALIZADO COM CONSISTENCIA ===" -ForegroundColor Green
Write-Host "Snapshot final: $snapshotInfoPath" -ForegroundColor Green
Write-Host "Tempo total ~= $totalHours horas" -ForegroundColor Green
Write-Host "Timeouts contornados: $script:timeoutCount" -ForegroundColor Green
Write-Host "Log: $logPath" -ForegroundColor Green
Write-Host "Estado: $statePath" -ForegroundColor Green
Write-Host "Divergencias: $diffPath" -ForegroundColor Green

if (Test-Path $tempDir) {
    Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}
