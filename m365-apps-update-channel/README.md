# Microsoft 365 Apps update channel

Intune detection and remediation pair for the Click-to-Run update channel.

- `Detect-M365AppsChannel.ps1` reads `UpdateChannel` under `HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration`. Exit 0 if it contains the Monthly Enterprise Channel GUID `55336b82-a18d-4dd6-b5f6-9e5095c314a6`. Otherwise exit 1.
- `Remediate-M365AppsChannel.ps1` runs `OfficeC2RClient.exe /changesetting Channel=MonthlyEnterprise` and starts the Office Automatic Updates 2.0 scheduled task.

Note: the detection variable is named `$cdn`, but it reads `UpdateChannel`, not `CDNBaseUrl`. Those two values can disagree. This pair checks the configured update channel only.

The channel GUIDs are Microsoft's public channel IDs, not tenant IDs.
