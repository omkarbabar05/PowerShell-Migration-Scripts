function Migrate-Rules {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt
    )
    Write-Log "Syncing Inbox Rules (best effort)"
    
    try {
        # Try to get rules from source
        $srcRules = $Src.GetInboxRules()
        
        if ($srcRules -and $srcRules.Rules -and $srcRules.Rules.Count -gt 0) {
            Write-Log "Found $($srcRules.Rules.Count) rules in source mailbox"
            
            foreach ($rule in $srcRules.Rules) {
                try {
                    # Log rule details for manual review
                    $ruleInfo = @(
                        "Name: $($rule.DisplayName)",
                        "Enabled: $($rule.IsEnabled)",
                        "Priority: $($rule.Priority)"
                    )
                    
                    if ($rule.Conditions) {
                        $ruleInfo += "Conditions: $($rule.Conditions.GetType().Name)"
                    }
                    
                    if ($rule.Actions) {
                        $ruleInfo += "Actions: $($rule.Actions.GetType().Name)"
                    }
                    
                    Write-Log "Rule captured for manual review: $($ruleInfo -join ', ')" 'INFO'
                    
                    # Note: EWS CreateRule is often restricted in Exchange Online
                    # Most rules need to be recreated manually or via PowerShell cmdlets
                    
                } catch {
                    Write-Log "Could not process rule '$($rule.DisplayName)': $($_.Exception.Message)" 'WARN'
                }
            }
            
            Write-Log "Rules migration completed. $($srcRules.Rules.Count) rules logged for manual review."
            Write-Log "Note: Most Exchange Online tenants require rules to be recreated manually or via PowerShell cmdlets." 'WARN'
            
        } else {
            Write-Log "No rules found in source mailbox"
        }
        
    } catch {
        $errorMsg = $_.Exception.Message
        
        if ($errorMsg -match "property.*Rules.*cannot be found") {
            Write-Log "Rules property not accessible - this is normal in some Exchange configurations" 'INFO'
        } elseif ($errorMsg -match "not supported") {
            Write-Log "Rules access not supported in this Exchange configuration" 'INFO'  
        } elseif ($errorMsg -match "permission") {
            Write-Log "Insufficient permissions to read rules - this is common with delegated access" 'INFO'
        } else {
            Write-Log "Rules migration failed: $errorMsg" 'ERROR'
        }
        
        Write-Log "Rules migration skipped. Manual rule recreation may be required." 'INFO'
    }
}