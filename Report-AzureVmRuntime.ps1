<#
.SYNOPSIS
    Calcule le temps de fonctionnement journalier des VMs Azure a partir de l'Activity Log.

.DESCRIPTION
    Ce script produit un rapport de runtime par VM et par jour, base sur les evenements
    Activity Log (Start / Deallocate). Il gere :
      - Les intervalles [Start -> Deallocate] par VM (cle = ResourceId)
      - Le decoupage des intervalles qui traversent minuit
      - Les cas limites : start double, deallocate orphelin, intervalle ouvert en fin de periode
      - La compatibilite PS 5.1 et PS 7 / Cloud Shell (OperationName string ou objet)

    Fichiers produits :
      - runtime_by_day_by_vm.csv              : runtime cumule par VM et par jour
      - vm_concurrent_per_minute.csv          : nb de VMs en execution simultanee par minute, par region (Location, VmCount)
      - vm_concurrent_per_minute_by_sub.csv   : nb de VMs en execution simultanee par minute, par subscription

.PREREQUISITES
    Modules Az requis :
        Install-Module Az.Accounts, Az.Monitor, Az.ResourceGraph -Scope CurrentUser -Force
    Authentification :
        Connect-AzAccount
        Connect-AzAccount -ServicePrincipal -Credential $cred -TenantId "xxx"

.PARAMETER SubscriptionIds
    IDs de subscriptions ou "all" pour toutes.
    Mutuellement alternatif avec -SubscriptionNamePattern.

.PARAMETER SubscriptionNamePattern
    Pattern (contient) sur le nom des subscriptions. Ex : "azlog".

.PARAMETER StartTime
    Debut de la periode. Defaut : 7 derniers jours.
    L'Activity Log Azure couvre au maximum 90 jours.

.PARAMETER EndTime
    Fin de la periode. Defaut : maintenant.

.PARAMETER OutputPath
    Repertoire de sortie. Defaut : repertoire courant.

.PARAMETER IncludeCaller
    Inclure l'identite ayant declenche chaque operation dans vm_intervals.csv.

.PARAMETER Regions
    Filtrer certaines regions Azure (ex : @("francecentral","westeurope")).

.PARAMETER Tags
    Hashtable de tags pour filtrer les VMs (ex : @{Environment="Prod"}).

.PARAMETER MaxRecordPerSubscription
    Maximum d'evenements Activity Log par subscription. Defaut : 5000.

.PARAMETER ExportJson
    Exporter egalement les resultats en JSON.

.EXAMPLE
    # 7 derniers jours, toutes subscriptions
    .\Report-AzureVmRuntime.ps1 -SubscriptionIds "all" -OutputPath C:\Temp

.EXAMPLE
    # 30 jours, subscriptions dont le nom contient "prod"
    .\Report-AzureVmRuntime.ps1 `
        -SubscriptionNamePattern "prod" `
        -StartTime (Get-Date).AddDays(-30) `
        -OutputPath C:\Temp `
        -IncludeCaller

.EXAMPLE
    # IDs explicites, region filtree
    .\Report-AzureVmRuntime.ps1 `
        -SubscriptionIds @("sub-id-1","sub-id-2") `
        -StartTime (Get-Date).AddDays(-14) `
        -Regions @("francecentral","westeurope") `
        -OutputPath C:\Temp

.NOTES
    ======================================================================
    LIMITATIONS
    ======================================================================
    1. RETENTION 90 JOURS    : l'Activity Log natif Azure couvre 90 jours max.
    2. ETAT INITIAL INCONNU  : si une VM etait deja en cours d'execution avant
       -StartTime, l'intervalle n'est pas connu. Le script loggue un WARNING
       et ne cree pas d'intervalle fictif (best effort).
    3. RESTART               : ignore volontairement (ne cree ni ne ferme
       d'intervalle).
    4. PERMISSIONS           : Reader + Microsoft.Insights/eventtypes/values/read
    5. COMPATIBILITE         : PS 5.1 et PS 7 / Azure Cloud Shell.
    ======================================================================
    REGLES D'ETAT
    ======================================================================
    "Running"            = PowerState/running
    "Stopped (Allocated)"= PowerState/stopped  (facture / ressources allouees)
    "Deallocated"        = PowerState/deallocated
    ======================================================================
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(HelpMessage = "IDs de subscriptions ou 'all'.")]
    [string[]]$SubscriptionIds,

    [Parameter(HelpMessage = "Pattern sur le nom des subscriptions, ex : 'prod'.")]
    [string]$SubscriptionNamePattern,

    [Parameter()]
    [datetime]$StartTime = (Get-Date).AddDays(-7),

    [Parameter()]
    [datetime]$EndTime = (Get-Date),

    [Parameter()]
    [string]$OutputPath = (Get-Location).Path,

    [Parameter()]
    [switch]$IncludeCaller,

    [Parameter()]
    [string[]]$Regions,

    [Parameter()]
    [hashtable]$Tags,

    [Parameter()]
    [int]$MaxRecordPerSubscription = 5000,

    [Parameter()]
    [switch]$ExportJson
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# =========================================================================
#region HELPERS
# =========================================================================

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("INFO","WARN","ERROR","SUCCESS","DEBUG")]
        [string]$Level = "INFO"
    )
    $ts  = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $col = switch ($Level) {
        "INFO"    { "Cyan"   }
        "WARN"    { "Yellow" }
        "ERROR"   { "Red"    }
        "SUCCESS" { "Green"  }
        "DEBUG"   { "Gray"   }
    }
    Write-Host "[$ts][$Level] $Message" -ForegroundColor $col
}

function Invoke-WithRetry {
    param(
        [scriptblock]$ScriptBlock,
        [int]$MaxAttempts = 3,
        [int]$InitialDelaySeconds = 10
    )
    $attempt = 0
    $delay   = $InitialDelaySeconds
    while ($attempt -lt $MaxAttempts) {
        try   { return & $ScriptBlock }
        catch {
            $attempt++
            if ($attempt -ge $MaxAttempts) { throw }
            Write-Log "Tentative $attempt/$MaxAttempts echouee : $($_.Exception.Message). Attente ${delay}s..." -Level WARN
            Start-Sleep -Seconds $delay
            $delay *= 2
        }
    }
}

function Get-AllAzGraphResults {
    <#
    .SYNOPSIS Pagine Search-AzGraph (max 1000 resultats par page).
    #>
    param([string]$Query, [string[]]$SubscriptionList)

    $allResults = [System.Collections.Generic.List[PSObject]]::new()
    $skipToken  = $null
    $pageSize   = 1000

    do {
        $params = @{ Query = $Query; Subscription = $SubscriptionList; First = $pageSize }
        if ($skipToken) { $params['SkipToken'] = $skipToken }
        $pageResult = Invoke-WithRetry -ScriptBlock { Search-AzGraph @params }
        foreach ($item in $pageResult.Data) { $allResults.Add($item) }
        $skipToken = $pageResult.SkipToken
    } while ($skipToken)

    return $allResults
}

function Get-AzLogEventValue {
    <#
    .SYNOPSIS
        Lit une propriete (Value ou LocalizedValue) d'un objet OperationName/Status
        retourne par Get-AzLog, en gerant les deux shapes :
          - Ancien Az (PS 5.1) : PSObject avec .Value / .LocalizedValue
          - Nouveau Az (PS 7 / Cloud Shell) : string directe
    #>
    param($Obj, [string]$PropertyName = 'Value')

    if ($null -eq $Obj) { return '' }
    if ($Obj -is [string]) { return $Obj }
    $prop = $Obj.PSObject.Properties[$PropertyName]
    if ($prop) { return [string]$prop.Value }
    # Fallback : retourner la representation string de l'objet
    return [string]$Obj
}

#endregion

# =========================================================================
#region VALIDATION & INIT
# =========================================================================

Write-Log "=======================================================" -Level INFO
Write-Log " Report-AzureVmRuntime.ps1  |  Demarrage" -Level INFO
Write-Log "=======================================================" -Level INFO

# Validation periode
if (($EndTime - $StartTime).TotalDays -gt 90) {
    Write-Log "AVERTISSEMENT : periode > 90 jours. Activity Log limite a 90j (best effort)." -Level WARN
}
if ($EndTime -le $StartTime) {
    Write-Log "EndTime doit etre posterieur a StartTime." -Level ERROR
    throw "Parametre invalide : EndTime <= StartTime."
}

# Modules requis
foreach ($mod in @("Az.Accounts","Az.Monitor","Az.ResourceGraph")) {
    if (-not (Get-Module -Name $mod -ListAvailable)) {
        Write-Log "Module manquant : $mod. Install-Module $mod -Scope CurrentUser" -Level ERROR
        throw "Module Az requis manquant : $mod"
    }
}

# Authentification
$ctx = $null
try   { $ctx = Get-AzContext -ErrorAction Stop } catch {}
if (-not $ctx -or -not $ctx.Account) {
    Write-Log "Aucun contexte Azure. Lancez Connect-AzAccount." -Level ERROR
    throw "Non authentifie."
}
Write-Log "Authentifie en tant que : $($ctx.Account)" -Level SUCCESS

# Repertoire de sortie
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
    Write-Log "Repertoire de sortie cree : $OutputPath" -Level INFO
}

# Validation parametres de selection des subscriptions
if ((-not $SubscriptionIds -or $SubscriptionIds.Count -eq 0) -and (-not $SubscriptionNamePattern)) {
    Write-Log "Fournir -SubscriptionIds ou -SubscriptionNamePattern." -Level ERROR
    throw "Parametre manquant."
}

# Resolution des subscriptions
Write-Log "Resolution des subscriptions..." -Level INFO
$resolvedSubs = $null

if ($SubscriptionIds -and $SubscriptionIds.Count -gt 0) {
    if ($SubscriptionIds -contains "all") {
        $resolvedSubs = @(Get-AzSubscription | Where-Object { $_.State -eq "Enabled" })
        Write-Log "Mode 'all' : $($resolvedSubs.Count) subscriptions actives." -Level INFO
    }
    else {
        $tmpList = [System.Collections.Generic.List[PSObject]]::new()
        foreach ($subId in $SubscriptionIds) {
            try   { $tmpList.Add((Get-AzSubscription -SubscriptionId $subId -ErrorAction Stop)) }
            catch { Write-Log "Subscription introuvable : $subId" -Level WARN }
        }
        $resolvedSubs = @($tmpList)
    }
}
else {
    Write-Log "Mode pattern : '$SubscriptionNamePattern'..." -Level INFO
    $resolvedSubs = @(Get-AzSubscription |
        Where-Object { $_.State -eq "Enabled" -and $_.Name -ilike "*$SubscriptionNamePattern*" })
    Write-Log "$($resolvedSubs.Count) subscription(s) correspondent." -Level INFO
}

if (-not $resolvedSubs -or $resolvedSubs.Count -eq 0) {
    Write-Log "Aucune subscription valide. Arret." -Level ERROR
    throw "Aucune subscription valide."
}

Write-Log "Subscriptions cibles ($($resolvedSubs.Count)) :" -Level INFO
foreach ($s in $resolvedSubs) { Write-Log "  > $($s.Name) ($($s.Id))" -Level INFO }
Write-Log "Periode : $($StartTime.ToString('yyyy-MM-dd HH:mm')) --> $($EndTime.ToString('yyyy-MM-dd HH:mm'))" -Level INFO

#endregion

# =========================================================================
#region ETAPE 1 : Inventaire VM via Resource Graph
# =========================================================================

Write-Log "-------------------------------------------------------" -Level INFO
Write-Log "ETAPE 1/3 : Inventaire courant des VMs (Resource Graph)" -Level INFO

$kqlQuery = @"
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| extend osType  = tostring(properties.storageProfile.osDisk.osType)
| extend vmSize  = tostring(properties.hardwareProfile.vmSize)
| project
    subscriptionId,
    resourceGroup,
    name,
    location,
    vmId = id,
    osType,
    vmSize,
    tags
"@

if ($Regions -and $Regions.Count -gt 0) {
    $regionList = ($Regions | ForEach-Object { "'$_'" }) -join ","
    $kqlQuery  += "`n| where location in~ ($regionList)"
    Write-Log "Filtre regions : $($Regions -join ', ')" -Level INFO
}

$subIdList = @($resolvedSubs | Select-Object -ExpandProperty Id)

Write-Log "[RESOURCE-GRAPH] Search-AzGraph sur $($subIdList.Count) subscription(s) :" -Level INFO
($kqlQuery -split "`n") | ForEach-Object { Write-Log "  KQL> $_" -Level INFO }

try   { $rawVmData = @(Get-AllAzGraphResults -Query $kqlQuery -SubscriptionList $subIdList) }
catch { Write-Log "Erreur Resource Graph : $($_.Exception.Message)" -Level ERROR; throw }

Write-Log "VMs trouvees : $($rawVmData.Count)" -Level SUCCESS

# Map subId -> subName
$subNameMap = @{}
foreach ($s in $resolvedSubs) { $subNameMap[$s.Id.ToLower()] = $s.Name }

# Dictionnaire resourceId (lower) -> metadata VM pour enrichissement
$vmMetaIndex = @{}
foreach ($vm in $rawVmData) {

    # Filtre tags
    if ($Tags -and $Tags.Count -gt 0) {
        $vmTags = $vm.tags
        $match  = $true
        foreach ($k in $Tags.Keys) {
            if (-not $vmTags -or
                $vmTags.PSObject.Properties.Name -notcontains $k -or
                $vmTags.$k -ne $Tags[$k]) {
                $match = $false; break
            }
        }
        if (-not $match) { continue }
    }

    $subNorm = $vm.subscriptionId.ToLower()
    $subName = if ($subNameMap.ContainsKey($subNorm)) { $subNameMap[$subNorm] } else { 'Unknown' }
    $rid     = $vm.vmId.ToLower()

    $vmMetaIndex[$rid] = [PSCustomObject]@{
        SubscriptionId   = $vm.subscriptionId
        SubscriptionName = $subName
        ResourceGroup    = $vm.resourceGroup
        VMName           = $vm.name
        Location         = $vm.location
        ResourceId       = $vm.vmId
        OsType           = $vm.osType
        VmSize           = $vm.vmSize
    }
}
Write-Log "VMs retenues apres filtre tags : $($vmMetaIndex.Count)" -Level SUCCESS

#endregion

# =========================================================================
#region ETAPE 2 : Collecte Activity Log
# =========================================================================

Write-Log "-------------------------------------------------------" -Level INFO
Write-Log "ETAPE 2/3 : Collecte Activity Log" -Level INFO

<#
    Operationss pertinentes (OperationName.Value invariant EN) :
      microsoft.compute/virtualmachines/start/action      -> demarre la VM
      microsoft.compute/virtualmachines/deallocate/action -> desalloue la VM
      microsoft.compute/virtualmachines/restart/action    -> IGNORE (ne cree/ferme pas d'intervalle)

    On ne conserve que le statut "Succeeded" pour les calculs de runtime.
    (On capture aussi "Started" uniquement pour le debug eventuel.)

    COMPATIBILITE PS 5.1 vs PS 7 :
      Get-AzLog retourne OperationName comme PSObject (ancien Az) ou comme string (nouveau Az).
      La fonction Get-AzLogEventValue() normalise les deux cas.
#>

# Labels d'operations de demarrage (etat resultant : Running)
$startOps = @(
    "microsoft.compute/virtualmachines/start/action"
)
# Labels d'operations d'arret avec desallocation (etat resultant : Deallocated)
$deallocOps = @(
    "microsoft.compute/virtualmachines/deallocate/action"
)
# Labels d'operations a ignorer explicitement (ne brisent pas les intervalles)
$ignoreOps = @(
    "microsoft.compute/virtualmachines/restart/action"
)

# Collecte brute de tous les evenements (toutes subscriptions)
# Structure : hashtable resourceId.ToLower() -> List[PSCustomObject{Timestamp, OpType, Caller, RawOpValue}]
$eventsPerVm = @{}

foreach ($sub in $resolvedSubs) {
    Write-Log "  Activity Log --> $($sub.Name) ($($sub.Id))" -Level INFO
    Set-AzContext -SubscriptionId $sub.Id | Out-Null

    try {
        $logParams = @{
            StartTime        = $StartTime
            EndTime          = $EndTime
            ResourceProvider = "Microsoft.Compute"
            MaxRecord        = $MaxRecordPerSubscription
            WarningAction    = "SilentlyContinue"
        }

        # Affichage de la commande envoyee vers l'Activity Log (demande explicite)
        Write-Log ("  [GET-AZLOG] Get-AzLog" +
            " -StartTime '$($logParams.StartTime.ToString('yyyy-MM-dd HH:mm:ss'))'" +
            " -EndTime '$($logParams.EndTime.ToString('yyyy-MM-dd HH:mm:ss'))'" +
            " -ResourceProvider '$($logParams.ResourceProvider)'" +
            " -MaxRecord $($logParams.MaxRecord)" +
            " (subscription=$($sub.Id))") -Level INFO

        $rawLogs  = @(Invoke-WithRetry -ScriptBlock { Get-AzLog @logParams })
        Write-Log "    Evenements bruts recus : $($rawLogs.Count)" -Level INFO

        $accepted = 0
        $ignored  = 0

        foreach ($evt in $rawLogs) {
            try {
                # --- Lecture securisee OperationName (PS 5.1 objet / PS 7 string) ---
                $opVal   = (Get-AzLogEventValue -Obj $evt.OperationName -PropertyName 'Value').ToLower()
                $opLabel = (Get-AzLogEventValue -Obj $evt.OperationName -PropertyName 'LocalizedValue')
                if ($opLabel -eq '') { $opLabel = $opVal }

                # --- Lecture securisee Status ---
                $statusVal = (Get-AzLogEventValue -Obj $evt.Status -PropertyName 'Value').ToLower()

                # On ne traite que les evenements Succeeded
                if ($statusVal -ne 'succeeded') { $ignored++; continue }

                # Filtrer sur les operations VM (ResourceId doit contenir /virtualMachines/)
                $resourceId = $evt.ResourceId
                if (-not $resourceId -or $resourceId -notmatch '/virtualMachines/') { $ignored++; continue }

                # Determiner le type d'operation
                $opType = $null
                if ($startOps   -contains $opVal) { $opType = 'Start'    }
                elseif ($deallocOps -contains $opVal) { $opType = 'Deallocate' }
                elseif ($ignoreOps  -contains $opVal) { $ignored++; continue } # restart -> ignorer
                else {
                    # Fallback LocalizedValue (multi-langue)
                    $opLabelLow = $opLabel.ToLower()
                    if ($opLabelLow -match 'start' -and $opLabelLow -match 'virtual machine') {
                        $opType = 'Start'
                    }
                    elseif (($opLabelLow -match 'deallocate' -or $opLabelLow -match 'desallouer') `
                            -and $opLabelLow -match 'virtual machine') {
                        $opType = 'Deallocate'
                    }
                    else { $ignored++; continue }
                }

                # Filtre region (si specifie) via index VM
                $ridLow = $resourceId.ToLower()
                if ($Regions -and $Regions.Count -gt 0) {
                    $meta = if ($vmMetaIndex.ContainsKey($ridLow)) { $vmMetaIndex[$ridLow] } else { $null }
                    if ($meta -and $Regions -notcontains $meta.Location) { $ignored++; continue }
                }

                $caller = $null
                if ($IncludeCaller) { $caller = if ($evt.Caller) { $evt.Caller } else { 'Unknown' } }

                if (-not $eventsPerVm.ContainsKey($ridLow)) {
                    $eventsPerVm[$ridLow] = [System.Collections.Generic.List[PSObject]]::new()
                }
                $eventsPerVm[$ridLow].Add([PSCustomObject]@{
                    Timestamp    = $evt.EventTimestamp
                    OpType       = $opType
                    OpValue      = $opVal
                    OpLabel      = $opLabel
                    Status       = $statusVal
                    ResourceId   = $resourceId
                    CorrelationId= $evt.CorrelationId
                    Caller       = $caller
                    SubId        = $sub.Id
                    SubName      = $sub.Name
                })
                $accepted++
            }
            catch {
                Write-Log "    Evenement ignore (erreur) : $($_.Exception.Message)" -Level WARN
            }
        }
        Write-Log "    Acceptes : $accepted / $($rawLogs.Count)  |  Ignores/filtres : $ignored" -Level INFO
    }
    catch {
        Write-Log "    ERREUR Activity Log pour $($sub.Name) : $($_.Exception.Message)" -Level WARN
        Write-Log "    Continuation sur les autres subscriptions (best effort)." -Level WARN
    }
}

Write-Log "VMs avec au moins un evenement : $($eventsPerVm.Count)" -Level SUCCESS

#endregion

# =========================================================================
#region ETAPE 3 : Construction des intervalles et calcul du runtime
# =========================================================================

Write-Log "-------------------------------------------------------" -Level INFO
Write-Log "ETAPE 3/3 : Construction des intervalles Start->Deallocate" -Level INFO

<#
    ALGORITHME PAR VM
    -----------------
    1. Trier les evenements par Timestamp ASC.
    2. Machine a etats :
       - openStart = $null  (pas d'intervalle ouvert)
       - Pour chaque evenement :
           START      + openStart null    -> ouvrir l'intervalle (openStart = timestamp)
           START      + openStart non-null -> double start : ignorer (conserver le premier)
           DEALLOCATE + openStart non-null -> fermer l'intervalle [openStart, timestamp]
           DEALLOCATE + openStart null     -> orphan deallocate : logger et ignorer
    3. Apres tous les evenements : si openStart encore defini -> intervalle ouvert,
       fermer a EndTime et marquer IsOpenInterval = $true.

    DECOUPAGE PAR JOUR (midnight split)
    ------------------------------------
    Pour un intervalle [iStart, iEnd] :
      - Calculer chaque tranche [max(iStart, dayBegin), min(iEnd, dayEnd)]
      - Contribue RuntimeHours = (tranche.TotalHours) a la date de dayBegin
#>

$allIntervals  = [System.Collections.Generic.List[PSObject]]::new()
$allDayRows    = [System.Collections.Generic.List[PSObject]]::new()

foreach ($ridLow in $eventsPerVm.Keys) {

    $events = @($eventsPerVm[$ridLow] | Sort-Object Timestamp)

    # Recuperer les metadata VM (ResourceGraph ou reconstitution depuis l'evenement)
    $meta = if ($vmMetaIndex.ContainsKey($ridLow)) { $vmMetaIndex[$ridLow] } else { $null }

    # Reconstituer les metadata depuis le premier evenement si VM absente du Resource Graph
    # (VM supprimee, VM hors filtre tags, etc.)
    if (-not $meta -and $events.Count -gt 0) {
        $firstEvt    = $events[0]
        $rid         = $firstEvt.ResourceId
        $rgName      = if ($rid -match '/resourceGroups/([^/]+)/') { $Matches[1] } else { 'Unknown' }
        $vmName      = ($rid -split '/')[-1]
        $subNorm     = $firstEvt.SubId.ToLower()
        $subDispName = if ($subNameMap.ContainsKey($subNorm)) { $subNameMap[$subNorm] } else { $firstEvt.SubName }
        $meta = [PSCustomObject]@{
            SubscriptionId   = $firstEvt.SubId
            SubscriptionName = $subDispName
            ResourceGroup    = $rgName
            VMName           = $vmName
            Location         = 'unknown'
            ResourceId       = $rid
            OsType           = ''
            VmSize           = ''
        }
    }
    if (-not $meta) { continue }

    # ---- Machine a etats ----
    $openStart       = $null     # [datetime] ou $null
    $openStartCaller = $null
    $startCount      = 0
    $stopCount       = 0

    foreach ($evt in $events) {
        if ($evt.OpType -eq 'Start') {
            if ($null -eq $openStart) {
                # Ouvrir un nouvel intervalle
                $openStart       = $evt.Timestamp
                $openStartCaller = $evt.Caller
                $startCount++
                Write-Log "    [$($meta.VMName)] Start a $($evt.Timestamp.ToString('yyyy-MM-dd HH:mm'))" -Level DEBUG
            }
            else {
                # Double start : ignorer, conserver le premier
                Write-Log "    [$($meta.VMName)] Double Start ignore a $($evt.Timestamp.ToString('yyyy-MM-dd HH:mm')) (intervalle ouvert depuis $($openStart.ToString('yyyy-MM-dd HH:mm')))" -Level DEBUG
            }
        }
        elseif ($evt.OpType -eq 'Deallocate') {
            if ($null -ne $openStart) {
                # Fermer l'intervalle
                $stopCount++
                $interval = [PSCustomObject]@{
                    SubscriptionId   = $meta.SubscriptionId
                    SubscriptionName = $meta.SubscriptionName
                    ResourceId       = $meta.ResourceId
                    VMName           = $meta.VMName
                    ResourceGroup    = $meta.ResourceGroup
                    Location         = $meta.Location
                    IntervalStart    = $openStart
                    IntervalEnd      = $evt.Timestamp
                    DurationHours    = [math]::Round(($evt.Timestamp - $openStart).TotalHours, 4)
                    IsOpenInterval   = $false
                    StartCaller      = $openStartCaller
                    StopCaller       = $evt.Caller
                }
                $allIntervals.Add($interval)
                Write-Log "    [$($meta.VMName)] Intervalle clos : $($openStart.ToString('yyyy-MM-dd HH:mm')) --> $($evt.Timestamp.ToString('yyyy-MM-dd HH:mm')) ($($interval.DurationHours)h)" -Level DEBUG
                $openStart       = $null
                $openStartCaller = $null
            }
            else {
                # Orphan deallocate : pas de start correspondant dans la fenetre
                Write-Log "    [$($meta.VMName)] Orphan Deallocate a $($evt.Timestamp.ToString('yyyy-MM-dd HH:mm'))" -Level WARN
            }
        }
    }

    # Intervalle ouvert en fin de periode : fermer a EndTime
    if ($null -ne $openStart) {
        $stopCount++
        $interval = [PSCustomObject]@{
            SubscriptionId   = $meta.SubscriptionId
            SubscriptionName = $meta.SubscriptionName
            ResourceId       = $meta.ResourceId
            VMName           = $meta.VMName
            ResourceGroup    = $meta.ResourceGroup
            Location         = $meta.Location
            IntervalStart    = $openStart
            IntervalEnd      = $EndTime
            DurationHours    = [math]::Round(($EndTime - $openStart).TotalHours, 4)
            IsOpenInterval   = $true   # pas de Deallocate observe avant EndTime
            StartCaller      = $openStartCaller
            StopCaller       = $null
        }
        $allIntervals.Add($interval)
        Write-Log "    [$($meta.VMName)] Intervalle OUVERT : $($openStart.ToString('yyyy-MM-dd HH:mm')) --> EndTime $($EndTime.ToString('yyyy-MM-dd HH:mm')) ($($interval.DurationHours)h)" -Level DEBUG
    }

    # ---- Decoupage par jour (midnight split) + agregation ----
    # Regrouper les intervalles de cette VM par date
    # Structure intermediaire : date (string) -> cumulRuntimeHours
    $dayAccum = @{}   # "yyyy-MM-dd" -> [float]

    foreach ($iv in ($allIntervals | Where-Object { $_.ResourceId.ToLower() -eq $ridLow })) {
        $cursor    = [datetime]::new($iv.IntervalStart.Year, $iv.IntervalStart.Month, $iv.IntervalStart.Day)
        $ivEnd     = $iv.IntervalEnd

        while ($cursor -le $ivEnd) {
            $dayStart = $cursor
            $dayEnd   = $cursor.AddDays(1)   # minuit du lendemain

            $sliceStart = if ($iv.IntervalStart -gt $dayStart) { $iv.IntervalStart } else { $dayStart }
            $sliceEnd   = if ($ivEnd             -lt $dayEnd)   { $ivEnd             } else { $dayEnd   }

            if ($sliceEnd -gt $sliceStart) {
                $hours   = ($sliceEnd - $sliceStart).TotalHours
                $dateKey = $cursor.ToString("yyyy-MM-dd")
                if ($dayAccum.ContainsKey($dateKey)) {
                    $dayAccum[$dateKey] += $hours
                }
                else {
                    $dayAccum[$dateKey] = $hours
                }
            }
            $cursor = $dayEnd
        }
    }

    # Produire une ligne par date
    foreach ($dateKey in ($dayAccum.Keys | Sort-Object)) {
        $allDayRows.Add([PSCustomObject]@{
            SubscriptionId   = $meta.SubscriptionId
            SubscriptionName = $meta.SubscriptionName
            ResourceId       = $meta.ResourceId
            VMName           = $meta.VMName
            ResourceGroup    = $meta.ResourceGroup
            Location         = $meta.Location
            Date             = $dateKey
            RuntimeHours     = [math]::Round($dayAccum[$dateKey], 4)
            RuntimeMinutes   = [math]::Round($dayAccum[$dateKey] * 60, 1)
            StartEventsCount = $startCount
            StopEventsCount  = $stopCount
        })
    }
}

Write-Log "Intervalles construits : $($allIntervals.Count) (dont $( @($allIntervals | Where-Object { $_.IsOpenInterval }).Count ) ouverts)" -Level SUCCESS
Write-Log "Lignes journal runtime : $($allDayRows.Count)" -Level SUCCESS

#endregion

# =========================================================================
#region VM CONCURRENTES PAR MINUTE (sweep-line)
# =========================================================================

Write-Log "-------------------------------------------------------" -Level INFO
Write-Log "CALCUL : VM en execution simultanee par minute (sweep-line)" -Level INFO

# Bornes arrondies a la minute
$minuteStart  = [datetime]::new($StartTime.Year, $StartTime.Month, $StartTime.Day,
                                $StartTime.Hour,  $StartTime.Minute, 0)
$minuteEnd    = [datetime]::new($EndTime.Year,   $EndTime.Month,   $EndTime.Day,
                                $EndTime.Hour,    $EndTime.Minute,   0)
$totalMinutes = [int](($minuteEnd - $minuteStart).TotalMinutes) + 1

Write-Log "  Periode : $($minuteStart.ToString('yyyy-MM-dd HH:mm')) --> $($minuteEnd.ToString('yyyy-MM-dd HH:mm')) ($totalMinutes minutes)" -Level INFO

# ----- Tableaux de deltas (global + par subscription + par region) -----
$deltaGlobal    = [int[]]::new($totalMinutes + 2)
$subDeltaMap    = @{}   # subName   -> int[]
$regionDeltaMap = @{}   # location  -> int[]

foreach ($iv in $allIntervals) {
    $relStart = ($iv.IntervalStart - $minuteStart).TotalMinutes
    $relEnd   = ($iv.IntervalEnd   - $minuteStart).TotalMinutes

    $idxS = [int][math]::Floor($relStart)
    $idxE = [int][math]::Ceiling($relEnd)

    # Clamping hors periode
    if ($idxS -lt 0)             { $idxS = 0 }
    if ($idxS -ge $totalMinutes) { continue }
    if ($idxE -lt 0)             { continue }
    if ($idxE -gt $totalMinutes) { $idxE = $totalMinutes }

    # Delta global
    $deltaGlobal[$idxS]++
    $deltaGlobal[$idxE]--

    # Delta par subscription
    $sn = $iv.SubscriptionName
    if (-not $subDeltaMap.ContainsKey($sn)) {
        $subDeltaMap[$sn] = [int[]]::new($totalMinutes + 2)
    }
    $subDeltaMap[$sn][$idxS]++
    $subDeltaMap[$sn][$idxE]--

    # Delta par region
    $loc = if ($iv.Location) { $iv.Location } else { 'unknown' }
    if (-not $regionDeltaMap.ContainsKey($loc)) {
        $regionDeltaMap[$loc] = [int[]]::new($totalMinutes + 2)
    }
    $regionDeltaMap[$loc][$idxS]++
    $regionDeltaMap[$loc][$idxE]--
}

# ----- Parcours minute par minute -----
$globalConcurrentRows = [System.Collections.Generic.List[PSObject]]::new()
$subConcurrentRows    = [System.Collections.Generic.List[PSObject]]::new()
$regionConcurrentRows = [System.Collections.Generic.List[PSObject]]::new()

$runningTotal  = 0
$subRunning    = @{}
$regionRunning = @{}
foreach ($sn  in $subDeltaMap.Keys)    { $subRunning[$sn]    = 0 }
foreach ($loc in $regionDeltaMap.Keys) { $regionRunning[$loc] = 0 }

for ($idx = 0; $idx -lt $totalMinutes; $idx++) {
    $runningTotal += $deltaGlobal[$idx]
    $ts = $minuteStart.AddMinutes($idx).ToString('yyyy-MM-dd HH:mm')

    # Ligne globale
    $globalConcurrentRows.Add([PSCustomObject]@{
        Timestamp = $ts
        VmCount   = [math]::Max(0, $runningTotal)
    })

    # Lignes par subscription
    foreach ($sn in $subDeltaMap.Keys) {
        $subRunning[$sn] += $subDeltaMap[$sn][$idx]
        $subConcurrentRows.Add([PSCustomObject]@{
            Timestamp        = $ts
            SubscriptionName = $sn
            VmCount          = [math]::Max(0, $subRunning[$sn])
        })
    }

    # Lignes par region
    foreach ($loc in $regionDeltaMap.Keys) {
        $regionRunning[$loc] += $regionDeltaMap[$loc][$idx]
        $regionConcurrentRows.Add([PSCustomObject]@{
            Timestamp = $ts
            Location  = $loc
            VmCount   = [math]::Max(0, $regionRunning[$loc])
        })
    }
}

Write-Log "  Calcul termine : $($globalConcurrentRows.Count) points (global) + $($subConcurrentRows.Count) points (par subscription) + $($regionConcurrentRows.Count) points (par region)" -Level SUCCESS

#endregion

# =========================================================================
#region EXPORT
# =========================================================================

Write-Log "-------------------------------------------------------" -Level INFO
Write-Log "EXPORT --> $OutputPath" -Level INFO

# ---- runtime_by_day_by_vm.csv ----
$runtimePath = Join-Path $OutputPath "runtime_by_day_by_vm.csv"
if ($allDayRows.Count -gt 0) {
    $allDayRows |
        Sort-Object SubscriptionName, VMName, Date |
        Export-Csv -Path $runtimePath -NoTypeInformation -Encoding UTF8 -Force
}
else {
    # Creer un fichier vide avec en-tetes
    [PSCustomObject]@{
        SubscriptionId=''; SubscriptionName=''; ResourceId=''; VMName='';
        ResourceGroup=''; Location=''; Date=''; RuntimeHours=''; RuntimeMinutes='';
        StartEventsCount=''; StopEventsCount=''
    } | Export-Csv -Path $runtimePath -NoTypeInformation -Encoding UTF8 -Force
}
Write-Log "  OK runtime_by_day_by_vm.csv  ($($allDayRows.Count) lignes)" -Level SUCCESS

# ---- vm_events_raw.csv  (tous les evenements acceptes qui ont servi au calcul) ----
$eventsRawPath = Join-Path $OutputPath "vm_events_raw.csv"
$allRawEvents  = [System.Collections.Generic.List[PSObject]]::new()
foreach ($ridKey in $eventsPerVm.Keys) {
    $ridLow  = $ridKey
    $meta    = if ($vmMetaIndex.ContainsKey($ridLow)) { $vmMetaIndex[$ridLow] } else { $null }
    $vmName  = if ($meta) { $meta.VMName        } else { ($ridLow -split '/')[-1] }
    $rg      = if ($meta) { $meta.ResourceGroup } else { if ($ridLow -match '/resourcegroups/([^/]+)/') { $Matches[1] } else { 'unknown' } }
    $loc     = if ($meta) { $meta.Location      } else { 'unknown' }
    foreach ($ev in $eventsPerVm[$ridKey]) {
        $row = [ordered]@{
            SubscriptionId   = $ev.SubId
            SubscriptionName = $ev.SubName
            ResourceId       = $ev.ResourceId
            VMName           = $vmName
            ResourceGroup    = $rg
            Location         = $loc
            EventTimestamp   = $ev.Timestamp.ToString('yyyy-MM-dd HH:mm:ss')
            OpType           = $ev.OpType
            OperationValue   = $ev.OpValue
            OperationLabel   = $ev.OpLabel
            Status           = $ev.Status
            CorrelationId    = $ev.CorrelationId
        }
        if ($IncludeCaller) { $row['Caller'] = $ev.Caller }
        $allRawEvents.Add([PSCustomObject]$row)
    }
}
if ($allRawEvents.Count -gt 0) {
    $allRawEvents |
        Sort-Object SubscriptionName, VMName, EventTimestamp |
        Export-Csv -Path $eventsRawPath -NoTypeInformation -Encoding UTF8 -Force
}
else {
    [PSCustomObject]@{ Note = "Aucun evenement accepte dans la periode." } |
        Export-Csv -Path $eventsRawPath -NoTypeInformation -Encoding UTF8 -Force
}
Write-Log "  OK vm_events_raw.csv  ($($allRawEvents.Count) lignes)" -Level SUCCESS

# ---- vm_concurrent_per_minute.csv (par region, VmCount > 0) ----
$concurrentGlobalPath     = Join-Path $OutputPath "vm_concurrent_per_minute.csv"
$regionConcurrentFiltered = @($regionConcurrentRows | Where-Object { $_.VmCount -gt 0 })
if ($regionConcurrentFiltered.Count -gt 0) {
    $regionConcurrentFiltered |
        Sort-Object Timestamp, Location |
        Export-Csv -Path $concurrentGlobalPath -NoTypeInformation -Encoding UTF8 -Force
}
else {
    [PSCustomObject]@{ Timestamp = ''; Location = ''; VmCount = '' } |
        Export-Csv -Path $concurrentGlobalPath -NoTypeInformation -Encoding UTF8 -Force
}
Write-Log "  OK vm_concurrent_per_minute.csv  ($($regionConcurrentFiltered.Count) lignes avec VmCount>0 / $($regionConcurrentRows.Count) total)" -Level SUCCESS

# ---- vm_concurrent_per_minute_by_sub.csv (par subscription, VmCount > 0) ----
$concurrentSubPath     = Join-Path $OutputPath "vm_concurrent_per_minute_by_sub.csv"
$subConcurrentFiltered = @($subConcurrentRows | Where-Object { $_.VmCount -gt 0 })
if ($subConcurrentFiltered.Count -gt 0) {
    $subConcurrentFiltered |
        Sort-Object Timestamp, SubscriptionName |
        Export-Csv -Path $concurrentSubPath -NoTypeInformation -Encoding UTF8 -Force
}
else {
    [PSCustomObject]@{ Timestamp = ''; SubscriptionName = ''; VmCount = '' } |
        Export-Csv -Path $concurrentSubPath -NoTypeInformation -Encoding UTF8 -Force
}
Write-Log "  OK vm_concurrent_per_minute_by_sub.csv  ($($subConcurrentFiltered.Count) lignes avec VmCount>0 / $($subConcurrentRows.Count) total)" -Level SUCCESS

# ---- JSON optionnel ----
if ($ExportJson) {
    $allDayRows    | ConvertTo-Json -Depth 4 | Out-File (Join-Path $OutputPath "runtime_by_day_by_vm.json")    -Encoding UTF8 -Force
    $allRawEvents  | ConvertTo-Json -Depth 4 | Out-File (Join-Path $OutputPath "vm_events_raw.json")          -Encoding UTF8 -Force
    Write-Log "  OK fichiers JSON exportes." -Level SUCCESS
}

#endregion

# =========================================================================
#region RESUME
# =========================================================================

Write-Log "=======================================================" -Level INFO
Write-Log " RESUME D'EXECUTION" -Level INFO
Write-Log "=======================================================" -Level INFO

$totalHours = 0
if ($allDayRows.Count -gt 0) {
    $measureSum = ($allDayRows | Measure-Object RuntimeHours -Sum).Sum
    if ($measureSum) { $totalHours = $measureSum }
}

Write-Log " VMs avec evenements         : $($eventsPerVm.Count)" -Level INFO
Write-Log " Intervalles construits      : $($allIntervals.Count)" -Level INFO
$openCount = @($allIntervals | Where-Object { $_.IsOpenInterval }).Count
Write-Log "   dont intervalles ouverts  : $openCount (fermes a EndTime)" -Level INFO
Write-Log " Lignes runtime produites    : $($allDayRows.Count)" -Level INFO
Write-Log " Runtime total (toutes VMs) : $([math]::Round($totalHours,1)) heures" -Level INFO
Write-Log "" -Level INFO
Write-Log " Fichiers produits :" -Level INFO
Write-Log "   $runtimePath" -Level INFO
Write-Log "   $eventsRawPath" -Level INFO
Write-Log "   $concurrentGlobalPath" -Level INFO
Write-Log "   $concurrentSubPath" -Level INFO
Write-Log "=======================================================" -Level SUCCESS
Write-Log " Execution terminee avec succes." -Level SUCCESS
Write-Log "=======================================================" -Level SUCCESS

#endregion
