# Report-AzureVmRuntime
## ⚠️ **WARNING - DEMO REPOSITORY** ⚠️

**This is a demonstration repository for educational and testing purposes only. Use at your own risk.**

- ❌ **NO SUPPORT** - No technical support or assistance is provided
- ❌ **NO WARRANTY** - No guarantees of functionality, reliability, or suitability for any purpose
- ❌ **NO LIABILITY** - Authors are not responsible for any damages or issues arising from use
- ⚠️ **NOT PRODUCTION READY** - This code is not intended for production environments

By using this repository, you acknowledge and accept these limitations.

---

Script PowerShell qui calcule le **temps de fonctionnement journalier des VMs Azure** à partir de l'Activity Log, et génère des rapports CSV (et optionnellement JSON) exploitables sous Excel ou Power BI.

---

## Ce que fait le script

Le script interroge l'Activity Log Azure pour détecter les événements **Start** et **Deallocate** de chaque VM, reconstruit les intervalles d'exécution, puis produit trois fichiers de sortie :

| Fichier | Contenu |
|---|---|
| `runtime_by_day_by_vm.csv` | Runtime cumulé (en minutes) par VM et par jour |
| `vm_concurrent_per_minute.csv` | Nombre de VMs en exécution simultanée par minute, par région |
| `vm_concurrent_per_minute_by_sub.csv` | Nombre de VMs en exécution simultanée par minute, par subscription |

### Comportements gérés

- Intervalles `[Start → Deallocate]` par VM (clé = ResourceId)
- Découpage automatique des intervalles qui traversent minuit
- Cas limites : double Start, Deallocate orphelin, intervalle ouvert en fin de période
- Compatibilité **PowerShell 5.1** et **PowerShell 7 / Azure Cloud Shell**

### Limitations importantes

| # | Limitation |
|---|---|
| 1 | **Rétention 90 jours** : l'Activity Log Azure couvre au maximum 90 jours |
| 2 | **État initial inconnu** : si une VM était déjà en cours au moment de `-StartTime`, l'intervalle de départ est inconnu (WARNING loggué, aucun intervalle fictif créé) |
| 3 | **Restart ignoré** : les événements Restart ne créent ni ne ferment d'intervalle |

---

## Prérequis

### Modules PowerShell Az

```powershell
Install-Module Az.Accounts, Az.Monitor, Az.ResourceGraph -Scope CurrentUser -Force
```

### Authentification Azure

```powershell
# Connexion interactive
Connect-AzAccount

# Connexion avec Service Principal
$cred = Get-Credential
Connect-AzAccount -ServicePrincipal -Credential $cred -TenantId "<tenant-id>"
```

### Permissions Azure requises

- Rôle **Reader** sur les subscriptions ciblées
- Permission `Microsoft.Insights/eventtypes/values/read` (incluse dans Reader)

---

## Paramètres

| Paramètre | Type | Obligatoire | Défaut | Description |
|---|---|---|---|---|
| `-SubscriptionIds` | `string[]` | Non* | — | IDs de subscriptions ou `"all"` pour toutes |
| `-SubscriptionNamePattern` | `string` | Non* | — | Filtre par nom de subscription (contient). Ex : `"prod"` |
| `-StartTime` | `datetime` | Non | J-7 | Début de la période d'analyse |
| `-EndTime` | `datetime` | Non | Maintenant | Fin de la période d'analyse |
| `-OutputPath` | `string` | Non | Répertoire courant | Répertoire de sortie des fichiers |
| `-IncludeCaller` | `switch` | Non | — | Inclure l'identité ayant déclenché chaque opération |
| `-Regions` | `string[]` | Non | — | Filtrer sur certaines régions Azure |
| `-Tags` | `hashtable` | Non | — | Filtrer les VMs par tags |
| `-MaxRecordPerSubscription` | `int` | Non | `5000` | Nombre maximum d'événements Activity Log par subscription |
| `-ExportJson` | `switch` | Non | — | Exporter également les résultats en JSON |

> \* `-SubscriptionIds` et `-SubscriptionNamePattern` sont mutuellement alternatifs. L'un ou l'autre doit être fourni.

---

## Exemples d'utilisation

### 7 derniers jours – toutes les subscriptions

```powershell
.\Report-AzureVmRuntime.ps1 -SubscriptionIds "all" -OutputPath C:\Temp
```

### 90 jours – subscriptions dont le nom contient "prod"

```powershell
.\Report-AzureVmRuntime.ps1 `
    -SubscriptionNamePattern "prod" `
    -StartTime (Get-Date).AddDays(-90) `
    -OutputPath C:\Temp\rapport
```

### 30 jours – subscriptions dont le nom contient "prod" avec identité de l'appelant

```powershell
.\Report-AzureVmRuntime.ps1 `
    -SubscriptionNamePattern "prod" `
    -StartTime (Get-Date).AddDays(-30) `
    -OutputPath C:\Temp `
    -IncludeCaller
```

### IDs de subscriptions explicites – filtre région

```powershell
.\Report-AzureVmRuntime.ps1 `
    -SubscriptionIds @("xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx","yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy") `
    -StartTime (Get-Date).AddDays(-14) `
    -Regions @("francecentral","westeurope") `
    -OutputPath C:\Temp
```

### Filtre par tags avec export JSON

```powershell
.\Report-AzureVmRuntime.ps1 `
    -SubscriptionIds "all" `
    -StartTime (Get-Date).AddDays(-30) `
    -Tags @{ Environment = "Production" } `
    -OutputPath C:\Temp `
    -ExportJson
```

---