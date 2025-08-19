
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


param()


