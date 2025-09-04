function Migrate-Tasks {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt
    )
    Write-Log "Syncing Tasks"

    $srcTasksFolder = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Tasks)
    $tgtTasksFolder = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Tasks)

    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView(200)
    $more = $true
    $processedCount = 0
    
    while ($more) {
        $find = $Src.FindItems($srcTasksFolder, $view)
        
        if ($find.Items.Count -gt 0) {
            $Src.LoadPropertiesForItems($find.Items, [Microsoft.Exchange.WebServices.Data.PropertySet]::FirstClassProperties)
            
            foreach ($t in $find.Items) {
                try {
                    if ($t -isnot [Microsoft.Exchange.WebServices.Data.Task]) { continue }
                    
                    $newTask = New-Object Microsoft.Exchange.WebServices.Data.Task($Tgt)
                    
                    # Copy basic properties
                    if ($t.Subject) { $newTask.Subject = $t.Subject }
                    if ($t.Body) { $newTask.Body = $t.Body }
                    
                    # Copy dates - handle null values
                    try {
                        if ($t.StartDate) { $newTask.StartDate = $t.StartDate }
                    } catch {
                        Write-Log "Could not set StartDate: $($_.Exception.Message)" 'WARN'
                    }
                    
                    try {
                        if ($t.DueDate) { $newTask.DueDate = $t.DueDate }
                    } catch {
                        Write-Log "Could not set DueDate: $($_.Exception.Message)" 'WARN'
                    }
                    
                    # Copy completion percentage
                    try {
                        if ($null -ne $t.PercentComplete) { $newTask.PercentComplete = $t.PercentComplete }
                    } catch {
                        Write-Log "Could not set PercentComplete: $($_.Exception.Message)" 'WARN'
                    }
                    
                    # Copy importance
                    try {
                        if ($t.Importance) { $newTask.Importance = $t.Importance }
                    } catch {
                        Write-Log "Could not set Importance: $($_.Exception.Message)" 'WARN'
                    }
                    
                    # Save the task
                    $newTask.Save($tgtTasksFolder)
                    $processedCount++
                    Write-Log "Task migrated: $($t.Subject -or 'Untitled Task')"
                    
                } catch {
                    Write-Log "Task copy failed: $($_.Exception.Message)" 'ERROR'
                }
            }
        }
        
        $more = $find.MoreAvailable
        if ($more) { $view.Offset += $find.Items.Count }
    }
    
    Write-Log "Completed processing $processedCount tasks"
}