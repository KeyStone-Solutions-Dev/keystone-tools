<#
.SYNOPSIS
Logon script that creates a per-user folder on a file share and grants the user Full Control.

.DESCRIPTION
Emulates a Windows home folder on a custom share. At logon, creates <RootPath>\<username> if
it does not exist, then adds an explicit Full Control entry for the user that propagates to
all subfolders and files. Inheritance is not broken and existing permissions are not removed,
so admin access inherited from the root is retained.

Deploy as a User Logon Script via Group Policy (PowerShell Scripts tab), with the script
stored in SYSVOL. Set the share path in the GPO "Script Parameters" field, for example:
    -RootPath \\FS01\Home

The root folder needs these NTFS permissions for Domain Users or Authenticated Users
(advanced permissions, "This folder only"): List folder, Create folders, Read permissions.

.PARAMETER RootPath
UNC path of the share root that holds the user folders.

.EXAMPLE
.\New-PseudoHomeFolder.ps1 -RootPath \\FS01\Home

.NOTES
Requirements : Runs in the user's context at logon; no elevation needed.
Writes       : Creates one folder per user and adds one ACL entry for that user.
#>
[CmdletBinding()]
param(
    # CONFIGURE BEFORE DEPLOYMENT: pass -RootPath in the GPO Script Parameters field, or change this default.
    [ValidateNotNullOrEmpty()]
    [string]$RootPath = "\\Server-01\Home"
)

$folderPath = "$RootPath\$env:USERNAME"  # Path to the user's Home folder
$user = "$env:USERDOMAIN\$env:USERNAME"          # Current user's username

# Check if the folder exists
if (!(Test-Path $folderPath)) {
    # Create the folder if it doesn't exist
    New-Item -ItemType Directory -Path $folderPath | Out-Null

    # Get the current ACL (permissions), which includes inherited permissions
    $acl = Get-Acl $folderPath

    # Create a new access rule: Full Control for the user, applies to all files/subfolders
    $accessRule = New-Object System.Security.AccessControl.FileSystemAccessRule(
        $user, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow"
    )

    # Add the new rule to the ACL (does not remove or change inherited permissions)
    $acl.AddAccessRule($accessRule)

    # Apply the updated ACL to the folder
    Set-Acl $folderPath $acl
}