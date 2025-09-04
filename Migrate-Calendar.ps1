function Migrate-Calendar {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Src,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Tgt
    )
    Write-Log "Syncing Calendar"

    $srcCal = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Calendar)
    $tgtCal = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Calendar)

    # Choose a safe migration window (adjust if you need more history)
    $overallStart = (Get-Date).AddYears(-15)   # 15 years back
    $overallEnd   = (Get-Date).AddYears(  5)   # 5 years forward

    $windowStart = $overallStart
    while ($windowStart -lt $overallEnd) {
        $windowEnd = $windowStart.AddYears(2)
        if ($windowEnd -gt $overallEnd) { $windowEnd = $overallEnd }

        $cv = New-Object Microsoft.Exchange.WebServices.Data.CalendarView($windowStart, $windowEnd, 500)
        $more = $true
        while ($more) {
            $find = $Src.FindAppointments($srcCal, $cv)
            foreach ($it in $find.Items) {
                try {
                    $dst = New-Object Microsoft.Exchange.WebServices.Data.Appointment($Tgt)
                    $it.Load([Microsoft.Exchange.WebServices.Data.PropertySet]::FirstClassProperties)
                    $dst.Subject = $it.Subject
                    $dst.Body = $it.Body
                    $dst.Location = $it.Location
                    $dst.Start = $it.Start
                    $dst.End = $it.End
                    $dst.IsAllDayEvent = $it.IsAllDayEvent
                    $dst.RequiredAttendees.Clear()
                    foreach ($a in $it.RequiredAttendees) { $dst.RequiredAttendees.Add($a.Address) | Out-Null }
                    $dst.OptionalAttendees.Clear()
                    foreach ($a in $it.OptionalAttendees) { $dst.OptionalAttendees.Add($a.Address) | Out-Null }
                    [void]$dst.Save($tgtCal)
                } catch {
                    Write-Log "Calendar copy failed: $($_.Exception.Message)" 'ERROR'
                }
            }
            $more = $find.MoreAvailable
            if ($more) {
                # Move the window forward a bit to continue paging within the same 2-year slice
                $cv.StartDate = $cv.StartDate.AddMonths(12)
                $cv.EndDate   = $cv.EndDate.AddMonths(12)
            }
        }

        # Next 2-year slice
        $windowStart = $windowEnd
    }
}
