---
issue: none
status: OPEN
repo: u2giants/outlook-addin
---

# Outlook add-in (POP Tools): finish real-email testing

Consolidated 2026-12-06 from HANDOFF.d/2026-11-11T1825Z-ubuntu-claude-outlook-addin.md (unchanged in the repo; last commit 2026-11-11; no issues).

## Goal
Replace Albert's per-PC Outlook VBA macros with a classic Outlook COM add-in that installs once per PC and updates itself.

## Done when
Remove Pictures / Remove Attachments are proven on a real email copy; "Copy My View to All Folders" is proven; the add-in is installed on Albert's other PCs (his own double-click of Install.cmd).

## Current verified state (as of 2026-11-11; no newer activity found)
- v1.0.6 running on Windows host al8960ofc (ssh alias `4837`, user ahazan2); self-update proven (1.0.5 -> 1.0.6); retention stamping proven. Ribbon: Home "POP Tools" group = Remove Pictures, Remove Attachments; separate "POP Tools" tab = Retention Column + One-time Setup.
- Package published in Albert's Dropbox `ai\outlook-addin\` (two DLLs, Install.ps1, Install.cmd). Source https://github.com/u2giants/outlook-addin (PUBLIC; src/Connect.cs, Retention.cs, AttachmentKit.cs, Updater.cs, Ribbon.xml, deploy/Install.ps1).
- Not re-verified today.

## Remaining steps
1. On a Windows PC with classic Outlook: test Remove Pictures / Remove Attachments on a COPY of an email with an inline image and an attachment; confirm removal, note banner, save-to-folder. (Previously driven on al8960ofc via a scheduled task with /IT in the console session because SSH sessions are non-interactive.)
2. Test "Copy My View to All Folders" (rewritten View.Copy -> Views.Add + XML; untested).
3. Albert installs on his other PCs (Install.cmd) - his own action, not an approval.
4. Ship fixes: bump Version/AssemblyVersion/FileVersion in src/PopOutlookAddin.csproj (not the ReferenceAssemblies package version, which stays 1.0.3), `dotnet build src -c Release`, copy PopOutlookAddin.dll (+ Install.ps1 if changed) into Dropbox ai/outlook-addin.

## Traps and learnings
- v1.0.1 crashed Outlook (IDTExtensibility2 `ref Array custom` must be SafeArray of VARIANT; fixed in ComInterfaces.cs). Install.ps1 MessageBox throws when non-interactive. olkexplorer.officeUI was ReadOnly (installer clears/restores flag; backup *.pre-addin.bak). `schtasks /change` over SSH fails silently: use `/create /f` then `/run`. A blanket sed on versions also hits the ReferenceAssemblies version.
- Verify: `%LOCALAPPDATA%\PopOutlookAddin\PopOutlookAddin.dll` FileVersion; HKCU Outlook Addins\PopOutlookAddin.Connect LoadBehavior = 3; no Outlook Id 1000 events; addin.log. Classic Outlook on Windows only.

## Replaces
- 2026-11-11T1825Z-ubuntu-claude-outlook-addin.md

## Windows notes
This work is Windows-native; building was done on Linux with `dotnet build`, which also works on the new Windows 11 machine (install the .NET SDK). If Outlook is installed on the new machine, tests can run locally without the scheduled-task workaround.

## Next-session prompt
```text
Repo: u2giants/outlook-addin (C:\repos\outlook-addin). Read this handoff from the repo's HANDOFF.d on GitHub: HANDOFF.d/2026-12-06T1953Z-edge-dev3-claude-outlook-addin-testing.md (or the original 2026-11-11T1825Z-ubuntu-claude-outlook-addin.md). No GitHub issue exists. First action: on a Windows PC with classic Outlook, test Remove Pictures / Remove Attachments on a copy of an email, then test Copy My View to All Folders.
```
