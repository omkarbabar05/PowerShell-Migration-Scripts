function Copy-MessageBatch {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt,
        [System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.Item]]$Items,
        [Microsoft.Exchange.WebServices.Data.FolderId]$TargetFolderId
    )

    foreach ($email in $Items) {
        try {
            if ($email -isnot [Microsoft.Exchange.WebServices.Data.EmailMessage]) { continue }

            # Load full properties including timestamps
            $ps = New-Object Microsoft.Exchange.WebServices.Data.PropertySet([Microsoft.Exchange.WebServices.Data.BasePropertySet]::FirstClassProperties)
            $ps.Add([Microsoft.Exchange.WebServices.Data.ItemSchema]::MimeContent)
            $email.Load($ps)

            # Store original timestamps
            $originalReceived = $email.DateTimeReceived
            $originalSent = $email.DateTimeSent
            $originalCreated = $email.DateTimeCreated

            # Create new message from individual properties instead of MIME
            $newMsg = New-Object Microsoft.Exchange.WebServices.Data.EmailMessage($Tgt)
            
            # Copy basic properties
            $newMsg.Subject = $email.Subject
            $newMsg.Body = $email.Body
            
            # Copy recipients
            foreach ($recipient in $email.ToRecipients) {
                $newMsg.ToRecipients.Add($recipient.Address) | Out-Null
            }
            foreach ($recipient in $email.CcRecipients) {
                $newMsg.CcRecipients.Add($recipient.Address) | Out-Null
            }
            foreach ($recipient in $email.BccRecipients) {
                $newMsg.BccRecipients.Add($recipient.Address) | Out-Null
            }
            
            # Set sender if available
            if ($email.From -and $email.From.Address) {
                $newMsg.From = $email.From.Address
            }
            
            # Copy attachments
            foreach ($attachment in $email.Attachments) {
                if ($attachment -is [Microsoft.Exchange.WebServices.Data.FileAttachment]) {
                    $attachment.Load()
                    $newAttachment = $newMsg.Attachments.AddFileAttachment($attachment.Name, $attachment.Content)
                    $newAttachment.ContentType = $attachment.ContentType
                }
            }

            # Save the message first
            $newMsg.Save($TargetFolderId)

            # Now try to update timestamps using extended properties
            try {
                # Define extended properties for timestamps
                $prMessageDeliveryTime = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x0E06, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)
                $prClientSubmitTime = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x0039, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)
                $prCreationTime = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x3007, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)
                $prLastModifiedTime = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x3008, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)

                # Set the timestamps
                if ($originalReceived) {
                    $newMsg.SetExtendedProperty($prMessageDeliveryTime, $originalReceived.ToUniversalTime())
                }
                if ($originalSent) {
                    $newMsg.SetExtendedProperty($prClientSubmitTime, $originalSent.ToUniversalTime())
                }
                if ($originalCreated) {
                    $newMsg.SetExtendedProperty($prCreationTime, $originalCreated.ToUniversalTime())
                    $newMsg.SetExtendedProperty($prLastModifiedTime, $originalCreated.ToUniversalTime())
                }

                # Update the message
                $newMsg.Update([Microsoft.Exchange.WebServices.Data.ConflictResolutionMode]::AlwaysOverwrite)
                Write-Log "Email migrated with preserved timestamp: $originalReceived"
                
            } catch {
                Write-Log "Could not preserve timestamp: $($_.Exception.Message)" 'WARN'
            }

        } catch {
            Write-Log "Email copy failed: $($_.Exception.Message)" 'ERROR'
        }
    }
}

function Copy-MailItemsUnder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt,
        [Microsoft.Exchange.WebServices.Data.FolderId]$SrcFolder,
        [Microsoft.Exchange.WebServices.Data.FolderId]$TgtFolder
    )

    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView(50)  # Smaller batch size
    $more = $true
    $processedCount = 0
    
    while ($more) {
        $find = $Src.FindItems($SrcFolder, $view)

        if ($find.Items.Count -gt 0) {
            # Convert to generic list for the function
            $itemList = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.Item]'
            foreach ($item in $find.Items) {
                $itemList.Add($item)
            }
            
            Copy-MessageBatch -Src $Src -Tgt $Tgt -Items $itemList -TargetFolderId $TgtFolder
            $processedCount += $find.Items.Count
            Write-Log "Processed $processedCount emails so far..."
        }

        $more = $find.MoreAvailable
        if ($more) { $view.Offset += $find.Items.Count }
    }
    
    Write-Log "Completed processing $processedCount total emails"
}

function Migrate-MailboxItems {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt
    )

    # Default well-known mail folders
    $folders = @(
        @([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Inbox, 'Inbox'),
        @([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::SentItems, 'Sent Items'),
        @([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Drafts, 'Drafts')
    )

    foreach ($folderInfo in $folders) {
        try {
            $srcId = New-Object Microsoft.Exchange.WebServices.Data.FolderId($folderInfo[0])
            $tgtId = New-Object Microsoft.Exchange.WebServices.Data.FolderId($folderInfo[0])
            Write-Log "Starting migration of folder: $($folderInfo[1])"
            Copy-MailItemsUnder -Src $Src -Tgt $Tgt -SrcFolder $srcId -TgtFolder $tgtId
            Write-Log "Completed migration of folder: $($folderInfo[1])"
        } catch {
            Write-Log "Failed to migrate folder $($folderInfo[1]): $($_.Exception.Message)" 'ERROR'
        }
    }

    # Additional custom mail folders (IPF.Note)
    try {
        Write-Log "Starting migration of custom mail folders..."
        $root = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot)
        $fv = New-Object Microsoft.Exchange.WebServices.Data.FolderView(1000)
        $fv.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Deep
        $allFolders = $Src.FindFolders($root, $fv).Folders
        
        foreach ($folder in $allFolders) {
            if ($folder.FolderClass -and $folder.FolderClass.StartsWith("IPF.Note")) {
                # Skip system folders
                if ($folder.DisplayName -in @('Inbox', 'Sent Items', 'Drafts', 'Deleted Items', 'Junk Email', 'Outbox')) {
                    continue
                }
                
                try {
                    Write-Log "Migrating custom folder: $($folder.DisplayName)"
                    $targetFolderId = Ensure-Folder -Svc $Tgt -Parent $root -DisplayName $folder.DisplayName
                    Copy-MailItemsUnder -Src $Src -Tgt $Tgt -SrcFolder $folder.Id -TgtFolder $targetFolderId
                    Write-Log "Completed custom folder: $($folder.DisplayName)"
                } catch {
                    Write-Log "Failed to migrate custom folder $($folder.DisplayName): $($_.Exception.Message)" 'ERROR'
                }
            }
        }
    } catch {
        Write-Log "Failed to process custom folders: $($_.Exception.Message)" 'ERROR'
    }
}