# ClientScriptsModule.psm1

function Invoke-ClientScript {
    param (
        [string]$ClientFolder,

        # Only allow 'Audit' or 'Inventory' as valid options
        [ValidateSet("Audit", "Inventory", "Recommendation","Score","snapshot","All", IgnoreCase = $true)]
        [string]$Task
    )

    # Ensure the ClientFolder is provided
    if (-not $ClientFolder) {
        Write-Host "You must provide a valid client folder."
        return
    }


    # Set the date for the report
    $date = Get-Date -Format "MM_dd_yyyy"

    # Dynamically set paths based on the client folder name
    $sub = Import-Csv "E:\$ClientFolder\sub.csv"
    

    function Execute-Audit {
        foreach ($s1 in $sub) {
            $set = Set-AzContext -Subscription $s1.SubscriptionId -WarningAction SilentlyContinue -InformationAction SilentlyContinue -Tenant "1f3f9d61-e763-4e33-b8eb-e95c97f9f2ff"
            $excelFile = "E:\$ClientFolder\files\$($ClientFolder)_Allsubs_Tagaudit_$date.xlsx"
            $excelFile1 = "E:\$ClientFolder\files\$($ClientFolder)_Allsubs_Backupaudit_$date.xlsx"
            # Fetch resources with no tags
            $x1 = Get-AzResource
            $y1 = $x1 | Where {$_.Tags -eq $null -or $_.Tags -eq "" -or $_.Tags.Count -eq 0} | 
                Select @{Label="Subscription Name"; Expression={$set.Subscription.Name}},
                       @{Label="Subscription ID"; Expression={$set.Subscription.Id}},
                       Name, ResourceGroupName, ResourceType,
                       @{Name="Tags";Expression={($_.Tags.GetEnumerator() | ForEach-Object { "$($_.Key): $($_.Value)" }) -join ', '}} |
                Sort-Object -Property ResourceType

            # Export untagged resources to Excel
            $y1 = $y1 | Where-Object { $_ -ne $null -and $_ -ne '' }
            if ($y1) {
                $y1 | Export-Excel -Path $excelFile -WorksheetName "untagged" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light10
            } else {
                Write-Host "No valid data to export for untagged resources."
            }

            # Fetch resources with tags
            $y2 = $x1 | Where {$_.Tags -ne $null -and $_.Tags.Count -gt 0} | 
                Select-Object @{Label="Subscription Name"; Expression={$set.Subscription.Name}},
                               @{Label="Subscription ID"; Expression={$set.Subscription.Id}},
                               Name, ResourceGroupName, ResourceType,
                               @{Name="Tags";Expression={($_.Tags.GetEnumerator() | ForEach-Object { "$($_.Key): $($_.Value)" }) -join ', '}} |
                Sort-Object -Property ResourceType

            # Export tagged resources to Excel
            $y2 = $y2 | Where-Object { $_ -ne $null -and $_ -ne '' }
            if ($y2) {
                $y2 | Export-Excel -Path $excelFile -WorksheetName "tagged" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light12
            } else {
                Write-Host "No valid data to export for tagged resources."
            }

            # Recovery Services Vault data
            $vau = Get-AzRecoveryServicesVault
            $out = @()  # Initialize the $out array to store the results

            foreach ($r1 in $vau) {
                $Container = Get-AzRecoveryServicesBackupContainer -ContainerType AzureVM -VaultId $r1.ID
                foreach ($c1 in $Container) {
                    $BackupItem = Get-AzRecoveryServicesBackupItem -Container $c1 -WorkloadType AzureVM -VaultId $r1.ID
                    $out += $BackupItem
                }
            }

            # Select and export backup data to Excel
            $out1 = $out | Select @{Label="Subscription Name"; Expression={$set.Subscription.Name}},
                                @{Label="Subscription ID"; Expression={$set.Subscription.Id}},
                                @{Label="VM Name"; Expression={(Get-AzVM -ResourceId $_.VirtualMachineId).Name}},
                                ProtectionStatus, LastBackupStatus, LastBackupTime, ProtectionPolicyName, DeleteState, LatestRecoveryPoint, ContainerName, ContainerType
            $out1 = $out1 | Where-Object { $_ -ne $null -and $_ -ne '' }
            if ($out1) {
                $out1 | Export-Excel -Path $excelFile1 -WorksheetName "Backedup Items" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light6
            } else {
                Write-Host "No valid backup items to export."
            }

            # VMs without backup
            $backedUpVMs = $out | Select-Object -ExpandProperty VirtualMachineId
            $vms = Get-AzVM
            $vmsWithoutBackup = @()

            foreach ($vm in $vms) {
                if ($backedUpVMs -notcontains $vm.Id) {
                    $vmsWithoutBackup += $vm
                }
            }

            # Export VMs without backup to Excel
            if ($vmsWithoutBackup.Count -gt 0) {
                $out2 = $vmsWithoutBackup | Select-Object @{Label="Subscription Name"; Expression={$set.Subscription.Name}},
                                                       @{Label="Subscription ID"; Expression={$set.Subscription.Id}},
                                                       Name, ResourceGroupName, Location,
                                                       @{Label="Protection Status"; Expression={"Not Backed Up"}}
                $out2 | Export-Excel -Path $excelFile1 -WorksheetName "Not Backed Up VMs" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light6
            } else {
                Write-Host "No VMs without backup to export."
            }
	   $vaults = Get-AzRecoveryServicesVault
	   $results = @()
	foreach ($vault in $vaults) {
    # Set context to current vault
    Set-AzRecoveryServicesVaultContext -Vault $vault

    # Get policies in this vault
    $policies = Get-AzRecoveryServicesBackupProtectionPolicy -VaultId $vault.ID

    foreach ($policy in $policies) {
        # Get count of protected items under this policy
        $protectedItems = Get-AzRecoveryServicesBackupItem -BackupManagementType $policy.BackupManagementType -WorkloadType $policy.WorkloadType -VaultId $vault.ID | Where-Object { $_.ProtectionPolicyName -eq $policy.Name }
        $protectedItemCount = $protectedItems.Count

        # Extract schedule and retention policies
        $schedulePolicy = $policy.SchedulePolicy
        $retention = $policy.RetentionPolicy
        $tieringPolicy = $policy.TieringPolicy

        # Build result object
        $results += [PSCustomObject]@{
            "Subscription Name"              = $set.Subscription.Name
	    "Subscription ID"                = $set.Subscription.Id
            VaultName                        = $vault.Name
            VaultResourceGroup               = $vault.ResourceGroupName
            PolicyName                       = $policy.Name
            WorkloadType                     = $policy.WorkloadType
            BackupManagementType             = $policy.BackupManagementType
            ProtectedItemsCount              = $protectedItemCount
            DailyRetentionEnabled     = $retention.IsDailyScheduleEnabled
            DailyRetentionDays        = $retention.DailySchedule.DurationCountInDays
            WeeklyRetentionEnabled    = $retention.IsWeeklyScheduleEnabled
            WeeklyRetentionWeeks      = $retention.WeeklySchedule.DurationCountInWeeks
            WeeklyDays                = $retention.WeeklySchedule.DaysOfTheWeek -join ", "
            MonthlyRetentionEnabled   = $retention.IsMonthlyScheduleEnabled
            MonthlyRetentionMonths    = $retention.MonthlySchedule.DurationCountInMonths
            MonthlyScheduleType       = $retention.MonthlySchedule.RetentionScheduleType
            YearlyRetentionEnabled    = $retention.IsYearlyScheduleEnabled
            YearlyRetentionYears      = $retention.YearlySchedule.DurationCountInYears
            YearlyScheduleType        = $retention.YearlySchedule.RetentionScheduleType
            IsDifferentialBackupEnabled      = $policy.IsDifferentialBackupEnabled
            IsLogBackupEnabled               = $policy.IsLogBackupEnabled
            FullBackupSchedulePolicy         = $policy.FullBackupPolicy
            DifferentialBackupSchedulePolicy = $policy.DifferentialBackupPolicy
            LogBackupSchedulePolicy          = $policy.LogBackupPolicy
            FullBackupRetentionPolicy        = $policy.FullBackupRetentionPolicy
            DifferentialBackupRetentionPolicy= $policy.DifferentialBackupRetentionPolicy
            LogBackupRetentionPolicy         = $policy.LogBackupPolicy
            FullBackupTieringPolicy          = $policy.FullBackupTieringPolicy
        }
    }
}

# Export to Excel
$results | Export-Excel -Path $excelFile1 -WorksheetName "Backup Policy" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light8

        }
    }


    function Execute-Inventory {

    Invoke-ARI -TenantID "1f3f9d61-e763-4e33-b8eb-e95c97f9f2ff" -SubscriptionID $sub.SubscriptionId -SkipAdvisory AzureCloud -ReportDir "E:\$ClientFolder\files\" -ReportName "$($ClientFolder)_inventory_allsub_$date"

    }


    function Execute-recommendation {

        foreach ($s1 in $sub) {
        $set = Set-AzContext -Subscription $s1.SubscriptionId -WarningAction SilentlyContinue -InformationAction SilentlyContinue -Tenant "1f3f9d61-e763-4e33-b8eb-e95c97f9f2ff"
	$set1 = $set.Subscription.Id
        $subid = $set.Subscription.Id
        $rec = Get-AzAdvisorRecommendation
        # Function to get VM utilization
        $date = Get-Date -Format MM_dd_yyyy
        $excelFile = "E:\$ClientFolder\files\$($ClientFolder)_Advisor_recommendation_allsub_$date.xlsx"
        function Get-VMUtilization {
            param (
            [string]$vmName,
            [string]$resourceGroup
         )
        $metrics = @{}

        # Fetch CPU, Memory, and Network Utilization for the past 90 days
        $cpuUtil = Get-AzMetric -ResourceId "/subscriptions/$($subid)/resourceGroups/$resourceGroup/providers/Microsoft.Compute/virtualMachines/$vmName" -MetricName "Percentage CPU" -StartTime (Get-Date).AddDays(-90) -EndTime (Get-Date) -AggregationType Average -ResultType Data
        $memUtil = Get-AzMetric -ResourceId "/subscriptions/$($subid)/resourceGroups/$resourceGroup/providers/Microsoft.Compute/virtualMachines/$vmName" -MetricName "Available Memory Bytes" -StartTime (Get-Date).AddDays(-90) -EndTime (Get-Date)
    
        # Calculate average values for CPU and Memory utilization
        $cpuAvg = ($cpuUtil.Data | Measure-Object -Property Average -Average).Average
        $memAvg = ($memUtil.Data | Measure-Object -Property Average -Average).Average / 1GB  # Convert to GB

        $metrics["CPU (%)"] = [math]::Round($cpuAvg, 2)
        $metrics["Memory (GB)"] = [math]::Round($memAvg, 2)

        return $metrics
    }

    # Process the recommendations and check for subscription-level impact
    $costData = $rec | Where-Object { $_.Category -eq "Cost"} | ForEach-Object {
    $props = $_.ExtendedProperty.AdditionalProperties

# Fallback for Current SKU
if ($props.ContainsKey("currentSku")) {
    $currentSku = $props.currentSku
} elseif ($props.ContainsKey("sku")) {
    $currentSku = $props.sku
} elseif ($props.ContainsKey("displaySKU")) {
    $currentSku = $props.displaySKU
} else {
    $currentSku = "N/A"
}

# Fallback for Target SKU
if ($props.ContainsKey("targetSku")) {
    $targetSku = $props.targetSku
} else {
    $targetSku = "N/A"
}

# Fallback for Recommendation Message
if ($props.ContainsKey("recommendationMessage")) {
    $recommendationMessage = $props.recommendationMessage
} else {
    $recommendationMessage = "Consider $($currentSku)"
}

# Fallback for Recommendation Type
if ($props.ContainsKey("recommendationType")) {
    $recommendationType = $props.recommendationType
} else {
    $recommendationType = "N/A"
}

$lookback = if ($props.ContainsKey("lookbackPeriod")) { $props.lookbackPeriod }
                elseif ($props.ContainsKey("duration")) { $props.duration } else { "N/A" }

$region = if ($props.ContainsKey("region")) { $props.region }
                elseif ($props.ContainsKey("regionId")) { $props.regionId } else { "" }

# Extract CPU and Memory Utilization for 7-day data (advisor)
    $cpu7 = if ($props.ContainsKey("MaxCpuP95")) { $props.MaxCpuP95 } else { "" }
    $mem7 = if ($props.ContainsKey("MaxMemoryP95")) { $props.MaxMemoryP95 } else { "" }
    $net7 = if ($props.ContainsKey("axTotalNetworkP95")) { $props.axTotalNetworkP95 } else { "" }

    # If the impact is at the subscription level, get VMs matching the VM size and region
    if ($_.ImpactedField -eq "Microsoft.Subscriptions/subscriptions" -and $_.ImpactedValue -eq $set1  ) {
        $vmSize = $_.ExtendedProperty.AdditionalProperties.vmSize
        $region = $_.ExtendedProperty.AdditionalProperties.region

        # Fetch all VMs in the specified region and match the VM size
        $vmsInRegion = Get-AzVM -Location $region | Where-Object { $_.HardwareProfile.VmSize -eq $vmSize }
        $vmNames = $vmsInRegion | ForEach-Object { $_.Name } | Out-String
	
        $re = $vmsInRegion | ForEach-Object { $_.ResourceGroupName } | Out-String
        $v11 = $vmsInRegion.Name
        $v12 = $vmsInRegion.ResourceGroupName
        $vmMetrics1 = Get-VMUtilization -vmName $v11 -resourceGroup $v12
        # Prepare the data with impacted VM information
        [PSCustomObject]@{
            Impact                 = $_.Impact
            "Resource/VM Name"     = if ($vmNames) { $vmNames } else { $set.Subscription.Name }
            Remediation            = $_.ShortDescriptionProblem
            "Field"                = $_.ImpactedField
            "ResourceGroup Name"   = $re
            "Annual Saving Amount"   = $props.annualSavingsAmount
    "Saving Amount"          = $props.savingsAmount
    Currency                 = $props.savingsCurrency 
    "Recommended Quantity"   = $props.qty
    "Term"                   = $props.term
    "Lookbackup Period"      = $lookback
    "Region"                 = $region
    "Current SKU"            = $currentSku
    "Target SKU"             = $targetSku
    "Recommendation Message" = $recommendationMessage
    "Recommendation Type"    = $recommendationType
            "CPU (%)"              = $vmMetrics1["CPU (%)"]
            "Memory GB (90 days)"          = $vmMetrics1["Memory (GB)"]
	    "CPU % (7 days)"         = $cpu7
            "Memory % (7 days)"      = $mem7
            "Network Util (%)"       = $net7
            "Subscription Name"    = $set.Subscription.Name
            "Subscription ID"      = $set.Subscription.Id
        }
    } else {
        $v1 = $_.ImpactedValue
        $v2 = $_.ResourceGroupName
        $vmMetrics = Get-VMUtilization -vmName $v1 -resourceGroup $v2
        # For other impacted fields, just return the original data
        [PSCustomObject]@{
            Impact                 = $_.Impact
            "Resource/VM Name"     = $_.ImpactedValue
            Remediation            = $_.ShortDescriptionProblem
            "ResourceGroup Name"   = $_.ResourceGroupName
            "Annual Saving Amount"   = $props.annualSavingsAmount
    		"Saving Amount"          = $props.savingsAmount
    	Currency                 = $props.savingsCurrency 
    "Recommended Quantity"   = $props.qty
    "Term"                   = $props.term
    "Lookbackup Period"      = $lookback
    "Region"                 = $region
    "Current SKU"            = $currentSku
    "Target SKU"             = $targetSku
    "Recommendation Message" = $recommendationMessage
    "Recommendation Type"    = $recommendationType
            "CPU % (90 days)"              = $vmMetrics["CPU (%)"]
            "Memory GB (90 days)"          = $vmMetrics["Memory (GB)"]
		"CPU % (7 days)"         = $cpu7
            "Memory % (7 days)"      = $mem7
            "Network Util (%)"       = $net7
            "Subscription Name"    = $set.Subscription.Name
            "Subscription ID"      = $set.Subscription.Id
        }
    }
}



# Export the data with CPU, Memory, and Network utilization
if($costData){
$costData | Export-Excel -Path $excelFile  -WorksheetName "Cost" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -ConditionalText $t1 -Append -TableStyle Medium1
}
# Other categories export
$sec = $rec | where {$_.Category -eq "Security"} 
If($sec){
$sec| select Impact, ImpactedField, @{Label="Resource/VM Name"; Expression={$_.ImpactedValue} }, @{Label="Remediation"; Expression={$_.ShortDescriptionProblem} }, @{Label="ResourceGroup Name"; Expression={$_.ResourceGroupName}},@{Label="Subscription Name"; Expression={$set.Subscription.Name}},@{Label="Subscription ID"; Expression={$set.Subscription.Id}} | Sort-Object -Property Remediation | Export-Excel -Path $excelFile -WorksheetName "Security" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -ConditionalText $t1 -Append -TableStyle Medium10
}
$ha = $rec | where {$_.Category -eq "HighAvailability"} 
if($ha){
$ha| select Impact, ImpactedField, @{Label="Resource/VM Name"; Expression={$_.ImpactedValue} }, @{Label="Remediation"; Expression={$_.ShortDescriptionProblem} }, @{Label="ResourceGroup Name"; Expression={$_.ResourceGroupName}},@{Label="Subscription Name"; Expression={$set.Subscription.Name}},@{Label="Subscription ID"; Expression={$set.Subscription.Id}} | Sort-Object -Property Remediation | Export-Excel -Path $excelFile -WorksheetName "HighAvailability" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -ConditionalText $t1 -Append -TableStyle Medium11
}
$oe = $rec | where {$_.Category -eq "OperationalExcellence"} 
if($oe){
$oe| select Impact, ImpactedField, @{Label="Resource/VM Name"; Expression={$_.ImpactedValue} }, @{Label="Remediation"; Expression={$_.ShortDescriptionProblem} }, @{Label="ResourceGroup Name"; Expression={$_.ResourceGroupName}},@{Label="Subscription Name"; Expression={$set.Subscription.Name}},@{Label="Subscription ID"; Expression={$set.Subscription.Id}} | Sort-Object -Property Remediation | Export-Excel -Path $excelFile -WorksheetName "OperationalExcellence" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -ConditionalText $t1 -Append -TableStyle Medium12
}
# Get unattached Public IPs
# Get all Public IP Addresses where IpConfiguration is null (unassociated)
$publicIPs = Get-AzPublicIpAddress | Where-Object { $_.IpConfiguration -eq $null }

# Initialize an array to store the results
$publicIPDetails = @()

foreach ($ip in $publicIPs) {
    # Create a custom object with the required fields
    $publicIPDetails += [PSCustomObject]@{
        NAME             = $ip.Name
        "RESOURCE GROUP" = $ip.ResourceGroupName
        LOCATION         = $ip.Location
        "SUBSCRIPTION ID" = $set.Subscription.Id
        "Subcription Name" = $set.Subscription.Name
        "IP ADDRESS"     = $ip.IPAddress
    }
}

# Output the results in a table
if($publicIPDetails){
$publicIPDetails | Export-Excel -Path $excelFile -WorksheetName "Unassociated Public IPs" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Medium10
}
# Get unattached Disks
# Get all Disks where ManagedBy is null (unassociated disks)
$disks = Get-AzDisk | Where-Object { $_.ManagedBy -eq $null }

# Initialize an array to store the results
$diskDetails = @()

foreach ($disk in $disks) {
    # Create a custom object with the required fields
    $diskDetails += [PSCustomObject]@{
        NAME              = $disk.Name
        "STORAGE TYPE"    = $disk.Sku.Name
        "SIZE (GIB)"      = [math]::round($disk.DiskSizeGB, 2)  # Round size to two decimal places
        "RESOURCE GROUP"  = $disk.ResourceGroupName
        LOCATION          = $disk.Location
        "DISK STATE"      = $disk.ProvisioningState
        "SUBSCRIPTION ID" = $set.Subscription.Id
        "Subcription Name" = $set.Subscription.Name
    }
}

# Output the results in a table
if($diskDetails){
$diskDetails | Export-Excel -Path $excelFile -WorksheetName "Unattached Disks" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Medium10
}

# Get all Network Security Groups
$networkSecurityGroups = Get-AzNetworkSecurityGroup

# Initialize an array to store unattached NSGs
$unattachedNSGs = @()

foreach ($nsg in $networkSecurityGroups) {
    # Check if the NSG is associated with any network interface
    $associated = Get-AzNetworkInterface | Where-Object { $_.NetworkSecurityGroup.Id -eq $nsg.Id }
    
    # If not associated, add it to the unattached NSGs list
    if ($associated.Count -eq 0) {
        # Create a custom object with the required fields
        $unattachedNSGs += [PSCustomObject]@{
            NAME                   = $nsg.Name
            "RESOURCE GROUP"       = $nsg.ResourceGroupName
            LOCATION               = $nsg.Location
            "ASSOCIATED WITH"      = "None"  # Not associated with any network interface
            "CUSTOM SECURITY RULES" = [string](($nsg.SecurityRules))
            TAGS                   = if ($nsg.Tags) { ($nsg.Tags | ForEach-Object { "$($_.Key): $($_.Value)" } -join ', ') } else { 'None' }
            TYPE                   = $nsg.Type
            "SUBSCRIPTION ID" = $set.Subscription.Id
            "Subcription Name" = $set.Subscription.Name
        }
    }
}

# Output the results in a table
if($unattachedNSGs){
$unattachedNSGs | Export-Excel -Path $excelFile -WorksheetName "Unattached NSG" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Medium10
}


$rec | Select Category, ShortDescriptionProblem, ImpactedValue | Export-Excel -Path $excelFile -WorksheetName "Advisor table" -Append -PivotTableName Demo -PivotRows ShortDescriptionProblem -PivotData ImpactedValue -PivotFilter Category -HideSheet $true
}
    }


function Execute-score{
foreach ($s1 in $sub) {
$set = Set-AzContext -Subscription $s1.SubscriptionId -WarningAction SilentlyContinue -InformationAction SilentlyContinue -Tenant "1f3f9d61-e763-4e33-b8eb-e95c97f9f2ff"
$s2 = $set.Subscription.Id
$s3 = $set.Subscription.Name
$excelFile = "E:\$ClientFolder\files\score\$($s3)_Score_$($ClientFolder)_$($date).xlsx"
$token = (Get-AzAccessToken).Token
$headers = @{Authorization="Bearer $token"}
$t1 = Invoke-WebRequest -Method GET -Headers $headers -Uri "https://management.azure.com/subscriptions/$($s2)/providers/Microsoft.Advisor/advisorScore?api-version=2023-01-01" -UseBasicParsing
# Assuming the raw JSON content is stored in a variable or a file, e.g., "rawData.json"
$jsonContent = $t1.Content | Out-String | ConvertFrom-Json

# Define a helper function to extract relevant properties and create an array of objects
function Convert-ToTabularFormat {
    param($jsonData)
    
    # Create an array to hold the final results in a table-like format
    $table = @()

    # Loop through each object in the "value" array (can be nested, so we'll handle each section)
    foreach ($item in $jsonData.value) {
        $lastRefreshed = $item.properties.lastRefreshedScore
        $timeSeries = $item.properties.timeSeries
        $name = $item.name

        # Daily, Weekly, and Monthly score history
        foreach ($series in $timeSeries) {
            $aggregationLevel = $series.aggregationLevel
            foreach ($history in $series.scoreHistory) {
                $table += [PSCustomObject]@{
                    AggregationLevel = $aggregationLevel
                    Date = $history.date
                    Score = [math]::Round(($history.score),2)
                    #ConsumptionUnits = [math]::Round(($history.consumptionUnits),2)
                    ImpactedResourceCount = $history.impactedResourceCount
                    PotentialScoreIncrease = [math]::Round(($history.potentialScoreIncrease),2)
                    CategoryCount = $history.categoryCount
                    Name = $name
                }
            }
        }
    }

    # Output the table in a readable format
    return $table
}

# Call the function and pass the parsed JSON content
$table = Convert-ToTabularFormat -jsonData $jsonContent
#$date1 = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
# Display the result in a table format
#$table | Format-Table -AutoSize
$table | Group-Object -Property Name | ForEach-Object {
    $_.Group | Sort-Object -Property Date -Descending | Select-Object -First 1
} | Export-Excel -Path $excelFile -WorksheetName score -IncludePivotChart -PivotChartType Pie -PivotRows Name -PivotData Score
#$table | Export-Excel C:\score1.xlsx -WorksheetName score
}

}

function Execute-snapshot{

# Initialize an empty array to store snapshots
$snap = @()

# Loop through each subscription
foreach ($s1 in $sub) {
    # Set the context for the current subscription
    $set = Set-AzContext -SubscriptionId $s1.SubscriptionId -WarningAction SilentlyContinue -InformationAction SilentlyContinue -Tenant "1f3f9d61-e763-4e33-b8eb-e95c97f9f2ff"

    # Get the snapshots for the current subscription
    $t1 = Get-AzSnapshot

    # Loop through each snapshot and add the required details
    foreach ($snapshot in $t1) {
        $snapObject = [PSCustomObject]@{
            Name              = $snapshot.Name
            ResourceGroupName = $snapshot.ResourceGroupName
            TimeCreated       = $snapshot.TimeCreated
            OsType            = $snapshot.OsType
            DiskSizeGB        = $snapshot.DiskSizeGB
            ProvisioningState = $snapshot.ProvisioningState
            Incremental       = $snapshot.Incremental
            Location          = $snapshot.Location
            SubscriptionName  = $set.Subscription.Name  # Adding the subscription name
	    SubscriptionID  = $set.Subscription.Id        
}
        # Add the snapshot object to the $snap array
        $snap += $snapObject
    }
}

# Output the results
if($snap){
$snap | Export-Excel "E:\$ClientFolder\files\$($ClientFolder)_Snapshot-audit_$date.xlsx" -WorksheetName "snapshot" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append -TableStyle Light10
}

}

if ($Task -eq 'Audit') {
        Execute-Audit
    } elseif ($Task -eq 'Inventory') {
        Execute-Inventory
    } elseif ($Task -eq 'Recommendation') {
        Execute-recommendation
    } elseif ($Task -eq 'Score') {
        Execute-score
    } elseif ($Task -eq 'Snapshot') {
        Execute-snapshot
    } elseif ($Task -eq 'All') {
        Execute-Audit
        Execute-Inventory
        Execute-recommendation
        Execute-score
        Execute-snapshot
    }
}