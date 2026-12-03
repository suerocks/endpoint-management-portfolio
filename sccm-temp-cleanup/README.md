# User Temp cleanup

`Cleanup-UserTemp.ps1` walks `C:\Users` and deletes the contents of each profile's `AppData\Local\Temp` folder. It was used from an SCCM task sequence to free disk space ahead of a Windows 11 upgrade.

It writes a log to `C:\Temp\Cleanup-UserTemp-<ddMMyyyy>.log`.

It prints `0` at the end. That is output, not an exit code. Files that are in use are skipped because errors are silenced.

This deletes temp files for every profile on the device, including built-in profiles under `C:\Users`.
