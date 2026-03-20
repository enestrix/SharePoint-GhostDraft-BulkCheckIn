# SharePoint Online: Bulk Check-In Ghost Draft Files

PowerShell script to find and check in "ghost draft" files in SharePoint Online — files uploaded but never initially checked in. These files are **invisible** to all standard APIs (`Get-PnPListItem`, `Get-PnPFile`, REST) and only accessible via the hidden `GetCheckedOutFiles()` method.

## The Problem

When users upload files via Explorer View, drag & drop, or older sync clients to a library with "Require Check Out" enabled, files can end up in a limbo state: uploaded but never checked in. They're invisible to everyone except the admin page under **Library Settings → Manage files which have no checked in version**.

## What Doesn't Work

| Approach | Why it fails |
|----------|-------------|
| `Get-PnPListItem` + CAML filter on `CheckoutUser` | List View Threshold on large libraries (>5000 items) |
| `Get-PnPListItem -Fields "CheckoutUser"` | `CheckoutUser` is a File property, not a ListItem field — always `$null` |
| `Get-PnPFile -Url $path` | Ghost drafts don't exist as addressable files — "File not found" |
| REST `GetFileByServerRelativePath` | Same — "File not found" |
| `Set-PnPListItem -UpdateType SystemUpdate` for Editor restore | CheckIn overwrites Editor at version level; needs `UpdateOverwriteVersion` |

## What Works

```
GetCheckedOutFiles() → TakeOverCheckOut() → CheckIn → UpdateOverwriteVersion
```

One CSOM call retrieves all ghost drafts. Then per file: take ownership, check in (content preserved!), restore original Editor/Author.

## Setup

Register an Entra ID app for PnP PowerShell (one-time):

```powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP.PowerShell" -Tenant yourtenant.onmicrosoft.com
```

Note the Client ID from the output. You'll need it for every run.

## Usage

```powershell
# Dry run — list all ghost drafts, no changes
.\BulkCheckIn-GhostDrafts.ps1 -SiteURL "https://tenant.sharepoint.com/sites/MySite" -ListName "Documents" -ClientId "your-client-id-here" -WhatIf

# Execute
.\BulkCheckIn-GhostDrafts.ps1 -SiteURL "https://tenant.sharepoint.com/sites/MySite" -ListName "Documents" -ClientId "your-client-id-here"
```

## Gotchas

- `GetCheckedOutFiles` returns paths with a **doubled site prefix**: `/sites/X/sites/X/Library/...` — the script normalizes this automatically.
- `TakeOverCheckOut` transfers ownership to the current admin account. There's no `CheckInAs` in SharePoint — that's why we restore Editor/Author afterwards via `UpdateOverwriteVersion`.
- The `-WhatIf` switch lists all ghost drafts with resolved usernames without making any changes.

## Requirements

- [PnP.PowerShell](https://pnp.github.io/powershell/)
- Entra ID App Registration with `Sites.FullControl.All` delegate permission (see Setup)
- Site Collection Administrator permissions
- PowerShell 7.x recommended

## License

MIT
