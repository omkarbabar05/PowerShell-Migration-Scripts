function Migrate-Contacts {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt
    )
    Write-Log "Syncing Contacts"

    try {
        $srcContactsFolderId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Contacts
        )
        $tgtContactsFolderId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Contacts
        )

        $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView(200)
        $more = $true
        $processedCount = 0
        
        while ($more) {
            $find = $Src.FindItems($srcContactsFolderId, $view)
            
            if ($find.Items.Count -gt 0) {
                Write-Log "Found $($find.Items.Count) contacts to process..."
                
                # Load properties for all items at once
                $Src.LoadPropertiesForItems($find.Items, [Microsoft.Exchange.WebServices.Data.PropertySet]::FirstClassProperties)

                foreach ($c in $find.Items) {
                    try {
                        if ($c -isnot [Microsoft.Exchange.WebServices.Data.Contact]) { 
                            Write-Log "Skipping non-contact item: $($c.GetType().Name)" 'WARN'
                            continue 
                        }

                        # Create new contact
                        $newContact = New-Object Microsoft.Exchange.WebServices.Data.Contact($Tgt)

                        # Copy basic name properties
                        if (![string]::IsNullOrEmpty($c.GivenName)) { $newContact.GivenName = $c.GivenName }
                        if (![string]::IsNullOrEmpty($c.Surname)) { $newContact.Surname = $c.Surname }
                        if (![string]::IsNullOrEmpty($c.MiddleName)) { $newContact.MiddleName = $c.MiddleName }
                        if (![string]::IsNullOrEmpty($c.DisplayName)) { $newContact.DisplayName = $c.DisplayName }
                        if (![string]::IsNullOrEmpty($c.FileAs)) { $newContact.FileAs = $c.FileAs }

                        # Company and job info
                        if (![string]::IsNullOrEmpty($c.CompanyName)) { $newContact.CompanyName = $c.CompanyName }
                        if (![string]::IsNullOrEmpty($c.JobTitle)) { $newContact.JobTitle = $c.JobTitle }
                        if (![string]::IsNullOrEmpty($c.Department)) { $newContact.Department = $c.Department }

                        # Try to copy email addresses safely
                        try {
                            $EAK = [Microsoft.Exchange.WebServices.Data.EmailAddressKey]
                            if ($c.EmailAddresses -and $c.EmailAddresses.Count -gt 0) {
                                if ($c.EmailAddresses.Contains($EAK::EmailAddress1) -and ![string]::IsNullOrEmpty($c.EmailAddresses[$EAK::EmailAddress1].Address)) {
                                    $newContact.EmailAddresses[$EAK::EmailAddress1] = $c.EmailAddresses[$EAK::EmailAddress1]
                                }
                                if ($c.EmailAddresses.Contains($EAK::EmailAddress2) -and ![string]::IsNullOrEmpty($c.EmailAddresses[$EAK::EmailAddress2].Address)) {
                                    $newContact.EmailAddresses[$EAK::EmailAddress2] = $c.EmailAddresses[$EAK::EmailAddress2]
                                }
                                if ($c.EmailAddresses.Contains($EAK::EmailAddress3) -and ![string]::IsNullOrEmpty($c.EmailAddresses[$EAK::EmailAddress3].Address)) {
                                    $newContact.EmailAddresses[$EAK::EmailAddress3] = $c.EmailAddresses[$EAK::EmailAddress3]
                                }
                            }
                        } catch {
                            Write-Log "Could not copy email addresses: $($_.Exception.Message)" 'WARN'
                        }

                        # Try to copy phone numbers safely
                        try {
                            if ($c.PhoneNumbers -and $c.PhoneNumbers.Count -gt 0) {
                                $PHK = [Microsoft.Exchange.WebServices.Data.PhoneNumberKey]
                                if ($c.PhoneNumbers.Contains($PHK::BusinessPhone)) {
                                    $newContact.PhoneNumbers[$PHK::BusinessPhone] = $c.PhoneNumbers[$PHK::BusinessPhone]
                                }
                                if ($c.PhoneNumbers.Contains($PHK::HomePhone)) {
                                    $newContact.PhoneNumbers[$PHK::HomePhone] = $c.PhoneNumbers[$PHK::HomePhone]
                                }
                                if ($c.PhoneNumbers.Contains($PHK::MobilePhone)) {
                                    $newContact.PhoneNumbers[$PHK::MobilePhone] = $c.PhoneNumbers[$PHK::MobilePhone]
                                }
                            }
                        } catch {
                            Write-Log "Could not copy phone numbers: $($_.Exception.Message)" 'WARN'
                        }

                        # Try to copy physical addresses safely
                        try {
                            if ($c.PhysicalAddresses -and $c.PhysicalAddresses.Count -gt 0) {
                                $PAK = [Microsoft.Exchange.WebServices.Data.PhysicalAddressKey]
                                if ($c.PhysicalAddresses.Contains($PAK::Business)) {
                                    $newContact.PhysicalAddresses[$PAK::Business] = $c.PhysicalAddresses[$PAK::Business]
                                }
                                if ($c.PhysicalAddresses.Contains($PAK::Home)) {
                                    $newContact.PhysicalAddresses[$PAK::Home] = $c.PhysicalAddresses[$PAK::Home]
                                }
                            }
                        } catch {
                            Write-Log "Could not copy addresses: $($_.Exception.Message)" 'WARN'
                        }

                        # Save the contact
                        $newContact.Save($tgtContactsFolderId)
                        $processedCount++
                        
                        $contactName = $c.DisplayName
                        if ([string]::IsNullOrEmpty($contactName)) {
                            $contactName = "$($c.GivenName) $($c.Surname)".Trim()
                        }
                        if ([string]::IsNullOrEmpty($contactName)) {
                            $contactName = "Contact #$processedCount"
                        }
                        
                        Write-Log "Contact migrated: $contactName"
                        
                    } catch {
                        Write-Log "Contact copy failed: $($_.Exception.Message)" 'ERROR'
                        Write-Log "Contact details - GivenName: '$($c.GivenName)', Surname: '$($c.Surname)', DisplayName: '$($c.DisplayName)'" 'ERROR'
                    }
                }
            }
            
            $more = $find.MoreAvailable
            if ($more) { $view.Offset += $find.Items.Count }
        }
        
        Write-Log "Completed processing $processedCount contacts"
        
    } catch {
        Write-Log "Contact migration failed: $($_.Exception.Message)" 'ERROR'
        Write-Log "Stack trace: $($_.ScriptStackTrace)" 'ERROR'
    }
}