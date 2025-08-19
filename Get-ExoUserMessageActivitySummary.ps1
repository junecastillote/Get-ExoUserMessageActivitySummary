
# Get-ExoUserMessageActivitySummary.ps1

<#PSScriptInfo

.VERSION 1.0

.GUID 83b17422-3954-4287-afc5-a4b73a224a03

.AUTHOR June Castillote

.COMPANYNAME

.COPYRIGHT

.TAGS

.LICENSEURI https://github.com/junecastillote/Get-ExoUserMessageActivitySummary/blob/main/LICENSE

.PROJECTURI https://github.com/junecastillote/Get-ExoUserMessageActivitySummary

.ICONURI

.EXTERNALMODULEDEPENDENCIES

.REQUIREDSCRIPTS

.EXTERNALSCRIPTDEPENDENCIES

.RELEASENOTES


.PRIVATEDATA

#>

<#
.SYNOPSIS
    Get the user message count, last received date, last sent date, last read date inside Exchange Online mailboxes.
.DESCRIPTION
    Get the user message count, last received date, last sent date, last read date inside Exchange Online mailboxes.
    This script leverages the Exchange Online Management module to get mailbox details and Microsoft Graph API to read user message properties.
    The result can be returned to the console as an object and/or exported to CSV file.
.NOTES

.LINK
    https://github.com/junecastillote/Get-ExoUserMessageActivitySummary
.EXAMPLE

#>


[CmdletBinding()]
param (
    [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Alias(
        "GUID", "Name", "Identity", "PrimarySmtpAddress", "UserPrincipalName", "DistinguishedName",
        "LegacyExchangeDN", "SamAccountName", "Alias", "ExchangeGuid"
    )]
    [ValidateNotNullOrEmpty()]
    [string]$MailboxId,

    [Parameter()]
    [datetime]
    $StartDate,

    [Parameter()]
    [datetime]
    $EndDate,

    [Parameter()]
    [string]$OutputCsv,

    [Parameter()]
    [switch]$ReturnResult
)

begin {
    function ToLocalTime {
        param (
            [Parameter()]
            $Date
        )

        if (!$Date) {
            return $null
        }

        return ($Date.ToLocalTime())
    }

    $scriptStart = [System.Diagnostics.Stopwatch]::StartNew()

    $counter = 0

    $InformationPreference = 'Continue'

    $now = Get-Date

    if (!$StartDate) { $StartDate = ($now).AddDays(-7) }
    if (!$EndDate) { $EndDate = $now }

    if (-not $OutputCsv -and -not $ReturnResult) {
        Write-Verbose "Both -OutputCsv and -ReturnResult are not used. Enabling -ReturnResult by default."
        $ReturnResult = $true
    }

    if ($OutputCsv -and (Test-Path $OutputCsv)) {
        Write-Verbose "The output file [$OutputCsv)] already exists and will be overwritten."
        try {
            Remove-Item $OutputCsv -Force -Confirm:$false -ErrorAction Stop
        }
        catch {
            Write-Error $_.Exception
            break
        }

    }

    Write-Verbose "Report start date: $StartDate"
    Write-Verbose "Report End date: $EndDate"

}
process {

    $counter++

    $oldest_mail_in_range = ''
    $last_read = ''
    $last_received = ''
    $last_sent = ''

    try {
        $mailbox = Get-Mailbox -Identity $MailboxId -ErrorAction Stop
    }
    catch {
        Write-Error -ErrorRecord $_
        return  # skip this identity, keep processing pipeline
    }

    Write-Verbose "Processing [#$($counter)] Type: [$($mailbox.RecipientTypeDetails)] | Name: [$($mailbox.DisplayName) / $($mailbox.PrimarySmtpAddress)]"

    $start_date_string = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $end_date_string = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')

    # Get message count in given date range
    Write-Debug "   > Getting message count in range"
    $filter = "CreatedDateTime ge $start_date_string and CreatedDateTime le $end_date_string"
    # $message_count_in_range = 0
    $null = Get-MgUserMessage -UserId $mailbox.UserPrincipalName -CountVariable message_count_in_range -Filter $filter
    Write-Debug "      > $($message_count_in_range)"

    <#
    Note to self on "SEND AS / SEND ON BEHALF messages origin"
    - The Message "FROM" property contains the delegator's address
        - Example: USER_A "Send as"/"Send on behalf" of USER_B, then FROM = USER_B
    - The Message "SENDER" property contains the delegate's address
        - Example: USER_A "Send as"/"Send on behalf" of USER_B, then FROM = USER_A
    #>

    if ($message_count_in_range -gt 0) {
        # Get the last sent message (outgoing, based on SentDateTime)
        # condition
        #   * Sender email address matches the mailbox owner's email address
        Write-Debug "   > Getting last message sent"
        $filter = "sentDateTime ge $start_date_string and sentDateTime le $end_date_string and from/emailAddress/address eq '$($mailbox.PrimarySmtpAddress)'"
        $last_sent = (ToLocalTime (Get-MgUserMessage -UserId $($mailbox.UserPrincipalName) -Sort "SentDateTime desc" -Filter $filter -Top 1).ReceivedDateTime)
        Write-Debug "      > $(ToLocalTime $last_sent.SentDateTime)"

        # Get the last received message (incoming, based on ReceivedDateTime)
        # condition
        #   * sender is not the mailbox address
        Write-Debug "   > Getting last message received in range"
        $filter = "ReceivedDateTime ge $start_date_string and ReceivedDateTime le $end_date_string and from/emailAddress/address ne '$($mailbox.PrimarySmtpAddress)'"
        $last_received = (ToLocalTime (Get-MgUserMessage -UserId $($mailbox.UserPrincipalName) -Sort "ReceivedDateTime desc" -Filter $filter -Top 1).ReceivedDateTime)
        Write-Debug "      > $(ToLocalTime $last_received.ReceivedDateTime)"

        # Get the latest read message date (based on CreatedDateTime, excluding messages sent from the mailbox address.)
        Write-Debug "   > Getting last message read in range"
        $filter = "CreatedDateTime ge $start_date_string and CreatedDateTime le $end_date_string and from/emailAddress/address ne '$($mailbox.PrimarySmtpAddress)' and IsRead eq true"
        $last_read = (ToLocalTime (Get-MgUserMessage -UserId $($mailbox.UserPrincipalName) -Sort "CreatedDateTime desc" -Filter $filter -Top 1).CreatedDateTime)
        Write-Debug "      > $last_read"

        # Get the oldest message in the covered period (based on CreatedDateTime)
        Write-Debug "   > Getting oldest message in range"
        $filter = "CreatedDateTime ge $start_date_string and CreatedDateTime le $end_date_string"
        $oldest_mail_in_range = (ToLocalTime (Get-MgUserMessage -UserId $($mailbox.UserPrincipalName) -Sort "CreatedDateTime" -Filter $filter -Top 1).CreatedDateTime)
        Write-Debug "      > $oldest_mail_in_range"
    }

    $returnObj = ([PSCustomObject](
            [ordered]@{
                MailboxUPN                  = $mailbox.UserPrincipalName
                MailboxEmail                = $mailbox.PrimarySmtpAddress
                MailboxName                 = $mailbox.DisplayName
                MailboxType                 = $mailbox.RecipientTypeDetails
                MessageCount                = $message_count_in_range
                OldestMessageDateTime       = $oldest_mail_in_range
                LastMessageReceivedDateTime = $last_received
                LastMessageSentDateTime     = $last_sent
                LastMessageReadDateTime     = $last_read
                StartDate                   = $StartDate
                EndDate                     = $EndDate
                ReportDate                  = $now
            }
        ))

    if ($ReturnResult) { $returnObj }

    if ($OutputCsv) {
        $returnObj | Export-Csv -NoTypeInformation -Path $OutputCsv -Append
    }
}
end {
    if ($OutputCsv) {
        Write-Verbose "Results saved to [$((Resolve-Path $OutputCsv).Path)]"
    }

    $scriptStart.Stop()

    Write-Verbose ("Total script time: {0:N2} seconds" -f $scriptStart.Elapsed.TotalSeconds)
}


