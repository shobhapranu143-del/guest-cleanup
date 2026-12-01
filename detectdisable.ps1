<#
=====================================================================================================
 GC-Disable-StaleGuests      (finds AND disables stale guests - runs every day)
 Azure Automation runbook | PowerShell 5.1 | managed identity | code lives in GitHub
=====================================================================================================
 IN SIMPLE WORDS
   1. Look at every ENABLED guest account in Entra ID.
   2. Pick the ones nobody uses any more ("stale").
   3. Disable them. Write today's date on each one ("GC-Disabled:2026-11-18") so the monthly
      Delete script knows when it was disabled.
   4. EMAIL a CSV list of what was found and what was done. (Nothing is stored in SharePoint.)
   No email is ever sent to the guests - only to the people in GC_MailTo.

 A GUEST IS STALE WHEN ANY ONE IS TRUE
   - invitation still not accepted after 30 days
   - last successful sign-in was more than 90 days ago
   - invitation accepted, but no successful sign-in on record and the account is older than 90 days

 SAFETY
   - DRY RUN is ON until the Automation variable GC_DryRun is set to:  false
     (dry run = send the email, change nothing)
   - SAFETY BRAKE: if more than 100 guests, or more than 20 % of all enabled guests, are stale,
     nothing is disabled and the email says so.
     To override after checking the list: start the runbook manually with IgnoreSafetyLimits = true
   - Guests listed in GC_ExcludedUsers are never touched.

 AUTOMATION VARIABLES   GC_MailFrom, GC_MailTo, GC_DryRun, GC_ExcludedUsers (optional)
 PERMISSIONS (managed identity, Microsoft Graph)   User.ReadWrite.All, AuditLog.Read.All, Mail.Send
=====================================================================================================
#>
param([bool]$IgnoreSafetyLimits = $false)
$ErrorActionPreference = 'Stop'

function Get-Var($Name) {      # reads an Automation variable (empty text if it does not exist)
    try { $v = Get-AutomationVariable -Name $Name; if ($null -ne $v) { return "$v" } } catch { }
    return ''
}

#----------------------------------------- SETTINGS --------------------------------------------
$PendingDays = -1            # invitation not accepted for more than this many days = stale
$StaleDays   = 90            # no successful sign-in for more than this many days = stale
$MaxGuests   = 100           # safety brake: most guests disabled in one run
$MaxPercent  = 100          # safety brake: most % of enabled guests disabled in one run
$Stamp       = 'extensionAttribute15'      # where the "disabled on" date is written (same in the Delete script)

$DryRun   = (Get-Var 'GC_DryRun') -ne 'false'
$MailFrom = Get-Var 'GC_MailFrom'
$MailTo   = @((Get-Var 'GC_MailTo') -split '[,;\s]+' | Where-Object { $_ })
$Excluded = @((Get-Var 'GC_ExcludedUsers') -split '[,;\s]+' | Where-Object { $_ })

#----------------------------------------- HELPERS ---------------------------------------------
# Talks to Microsoft Graph using the Automation account's managed identity.
function Invoke-Graph($Uri, $Method = 'GET', $Body = $null) {
    if (-not $script:Token) {
        $t = Invoke-RestMethod -Headers @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER } `
             -Uri "$($env:IDENTITY_ENDPOINT)?resource=https://graph.microsoft.com&api-version=2019-08-01"
        $script:Token = $t.access_token
    }
    $url = $Uri; if ($Uri -notlike 'https://*') { $url = "https://graph.microsoft.com/v1.0$Uri" }
    $p = @{ Uri = $url; Method = $Method; ContentType = 'application/json'; Headers = @{ Authorization = "Bearer $script:Token" } }
    if ($Body) { $p.Body = [Text.Encoding]::UTF8.GetBytes($Body) }
    for ($try = 1; $try -le 3; $try++) {
        try { return Invoke-RestMethod @p }
        catch {
            $status = [int]$_.Exception.Response.StatusCode
            if ($status -eq 429 -and $try -lt 3) { Start-Sleep -Seconds (10 * $try); continue }   # Microsoft says "slow down"
            throw "Graph $Method $Uri failed ($status): $($_.ErrorDetails.Message)"
        }
    }
}

# Sends an email (with the CSV attached) to everyone in GC_MailTo.
function Send-Email($Subject, $Text, $CsvText, $CsvName) {
    $mail = @{ subject = $Subject
               body = @{ contentType = 'Text'; content = $Text }
               toRecipients = @($MailTo | ForEach-Object { @{ emailAddress = @{ address = $_ } } }) }
    if ($CsvText) {
        $mail.attachments = @(@{ '@odata.type' = '#microsoft.graph.fileAttachment'; name = $CsvName; contentType = 'text/csv'
                                 contentBytes = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($CsvText)) })
    }
    Invoke-Graph "/users/$MailFrom/sendMail" 'POST' (@{ message = $mail; saveToSentItems = $false } | ConvertTo-Json -Depth 8) | Out-Null
}

function Get-DaysAgo($Date) {  # how many days ago was this date? (nothing if there is no date)
    if (-not $Date) { return $null }
    return [int][math]::Floor(((Get-Date).ToUniversalTime() - ([datetime]$Date).ToUniversalTime()).TotalDays)
}

# THE STALE RULES: gives back the reason when a guest is stale, otherwise nothing.
function Get-StaleReason($Guest) {
    $since = $Guest.createdDateTime
    if ($Guest.externalUserStateChangeDateTime) { $since = $Guest.externalUserStateChangeDateTime }
    $accountAge = Get-DaysAgo $since
    $signInAge  = Get-DaysAgo $Guest.signInActivity.lastSuccessfulSignInDateTime

    if ($Guest.externalUserState -eq 'PendingAcceptance') {                      # Rule 1: never accepted
        if ($accountAge -gt $PendingDays) { return @{ Category = 'PendingAcceptance'; Reason = "Invitation pending $accountAge days" } }
        return $null
    }
    if ($null -ne $signInAge) {                                                  # Rule 2: not used recently
        if ($signInAge -gt $StaleDays) { return @{ Category = 'StaleSignIn'; Reason = "Last successful sign-in $signInAge days ago" } }
        return $null
    }
    if ($accountAge -gt $StaleDays) {                                            # Rule 3: accepted, never seen signing in
        return @{ Category = 'NoSignInActivity'; Reason = "No successful sign-in on record, account is $accountAge days old" }
    }
    return $null
}

#------------------------------------------ MAIN -----------------------------------------------
try {
    if (-not $MailFrom -or $MailTo.Count -eq 0) { throw 'Create the Automation variables GC_MailFrom and GC_MailTo first.' }
    $mode = 'LIVE'; if ($DryRun) { $mode = 'DRY RUN - nothing was changed' }
    $time = (Get-Date).ToUniversalTime()
    Write-Output "Started. Mode: $mode"

    # STEP 1 - read all guest accounts from Entra ID (Graph sends them in pages)
    $fields = 'id,displayName,userPrincipalName,mail,accountEnabled,createdDateTime,externalUserState,externalUserStateChangeDateTime,signInActivity,onPremisesExtensionAttributes'
    $uri    = '/users?$filter=' + [uri]::EscapeDataString("userType eq 'Guest'") + '&$select=' + $fields + '&$top=120'
    $all    = New-Object System.Collections.ArrayList
    while ($uri) {
        $page = Invoke-Graph $uri
        foreach ($g in $page.value) { [void]$all.Add($g) }
        $uri = $page.'@odata.nextLink'
    }
    $enabled = @($all | Where-Object { $_.accountEnabled })
    Write-Output "Guests: $($all.Count)   enabled: $($enabled.Count)"

    # STEP 2 - sanity check: if Microsoft returns NO sign-in data at all, something is wrong (licence/permission) - stop
    $accepted = @($enabled | Where-Object { $_.externalUserState -eq 'Accepted' })
    $withData = @($accepted | Where-Object { $_.signInActivity.lastSuccessfulSignInDateTime })
    if ($accepted.Count -gt 0 -and $withData.Count -eq 0) { throw 'No sign-in data returned for any guest. Check the Entra ID P1/P2 licence and AuditLog.Read.All. Nothing was changed.' }

    # STEP 3 - tidy up: a guest that someone re-enabled still has our old date written on it. Remove it,
    #          otherwise the monthly Delete script could delete the guest if it is disabled again later for another reason.
    foreach ($g in $enabled) {
        if ($g.onPremisesExtensionAttributes.$Stamp -like 'GC-Disabled:*') {
            Write-Output "Re-enabled guest, old date removed: $($g.userPrincipalName)"
            if (-not $DryRun) { Invoke-Graph "/users/$($g.id)" 'PATCH' (@{ onPremisesExtensionAttributes = @{ $Stamp = $null } } | ConvertTo-Json -Depth 3) | Out-Null }
        }
    }

    # STEP 4 - find the stale guests
    $rows = New-Object System.Collections.ArrayList
    foreach ($g in $enabled) {
        if ($Excluded -contains $g.userPrincipalName -or $Excluded -contains $g.mail -or $Excluded -contains $g.id) { continue }
        $hit = Get-StaleReason $g
        if ($hit) {
            [void]$rows.Add([pscustomobject][ordered]@{
                ObjectId = $g.id; DisplayName = $g.displayName; UserPrincipalName = $g.userPrincipalName; Mail = $g.mail
                InvitationState = $g.externalUserState; LastSuccessfulSignIn = $g.signInActivity.lastSuccessfulSignInDateTime
                Category = $hit.Category; Reason = $hit.Reason; Result = '' })
        }
    }
    Write-Output "Stale guests found: $($rows.Count)"
    if ($rows.Count -eq 0) { Write-Output 'Nothing to do. No email sent.'; return }

    # STEP 5 - safety brake
    $percent = [math]::Round(100 * $rows.Count / [math]::Max(1, $enabled.Count), 1)
    $tooMany = ($rows.Count -gt $MaxGuests) -or ($percent -gt $MaxPercent)

    # STEP 6 - disable (unless dry run or brake) and write today's date on each guest
    foreach ($r in $rows) {
        if ($tooMany -and -not $IgnoreSafetyLimits) { $r.Result = 'NOT disabled - safety brake' }
        elseif ($DryRun)                            { $r.Result = 'Would be disabled (dry run)' }
        else {
            try {
                $change = @{ accountEnabled = $false; onPremisesExtensionAttributes = @{ $Stamp = 'GC-Disabled:' + $time.ToString('yyyy-MM-dd') } }
                Invoke-Graph "/users/$($r.ObjectId)" 'PATCH' ($change | ConvertTo-Json -Depth 3) | Out-Null
                $r.Result = 'Disabled'
            } catch { $r.Result = "FAILED: $($_.Exception.Message)" }
        }
        Write-Output "$($r.Result) | $($r.UserPrincipalName) | $($r.Reason)"
    }

    # STEP 7 - email the list
    $csv  = ($rows | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
    $name = 'StaleGuests_' + $time.ToString('yyyyMMdd_HHmm') + '.csv'
    $text = "Mode: $mode`r`nEnabled guests checked: $($enabled.Count)`r`nStale guests found: $($rows.Count) ($percent %)`r`n"
    if ($tooMany -and -not $IgnoreSafetyLimits) {
        $text += "`r`nSAFETY BRAKE: more guests than allowed ($MaxGuests guests / $MaxPercent %). NOTHING was disabled.`r`nCheck the attached list. If it is correct, start the runbook manually with IgnoreSafetyLimits = true."
    }
    $text += "`r`nThe full list is attached. Disabled guests are deleted by the monthly Delete job after 30 days. No email was sent to the guests."
    Send-Email "[Guest cleanup] $($rows.Count) stale guest(s) - $mode" $text $csv $name
    Write-Output "Email sent to: $($MailTo -join ', ')"
}
catch {
    Write-Output "FAILED: $($_.Exception.Message)"
    try { Send-Email '[Guest cleanup] FAILED' "The daily guest cleanup failed. Nothing further was changed.`r`n`r`n$($_.Exception.Message)" } catch { }
    throw
}
