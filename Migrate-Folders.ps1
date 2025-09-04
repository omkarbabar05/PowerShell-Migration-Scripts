
function Sync-FolderTree {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt,
        [Microsoft.Exchange.WebServices.Data.FolderId]$SrcRoot,
        [Microsoft.Exchange.WebServices.Data.FolderId]$TgtRoot
    )
    Write-Log "Syncing folder structure..."

    $view = New-Object Microsoft.Exchange.WebServices.Data.FolderView(2000)
    $view.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Deep
    $srcFolders = $Src.FindFolders($SrcRoot, $view).Folders

    foreach ($sf in $srcFolders) {
        if ($sf.DisplayName -in @('Conversation History','Quick Step Settings')) { continue }
        # Build target path using ParentFolderId chain
        $stack = New-Object System.Collections.Stack
        $cur = $sf
        while ($true) {
            $stack.Push($cur.DisplayName)
            try { $cur = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Src, $cur.ParentFolderId) } catch { break }
            if (-not $cur -or -not $cur.DisplayName) { break }
        }

        $parent = $TgtRoot
        $segments = $stack.ToArray()
        if ($segments.Length -gt 1) {
            foreach ($segment in $segments[0..($segments.Length-2)]) {
                $parent = (Ensure-Folder -Svc $Tgt -Parent $parent -DisplayName $segment)
            }
        }
        [void](Ensure-Folder -Svc $Tgt -Parent $parent -DisplayName $sf.DisplayName)
    }
}
