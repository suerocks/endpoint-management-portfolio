# Autopilot pre-provisioning: Microsoft 365 Apps interrupted by restarts

Case study. Autopilot pre-provisioned, hybrid joined devices stalled at the Enrollment Status Page (ESP) in the user flow, and Microsoft 365 Apps was slow to appear or missing.

## Problem

- Recent pre-provisioned devices sat on **"Apps (Identifying)"** during the user flow.
- Office downloaded again and reinstalled.
- The ESP failed on timeout after about 1 hour 37 minutes.

Environment: Autopilot pre-provisioning with hybrid Microsoft Entra join, the default ESP profile assigned to all devices, and Microsoft 365 Apps deployed as the **built-in** app type (Office CSP) on the ESP blocking list.

## Investigation

A controlled pre-provisioning test on a fast connection reproduced the issue, which ruled out bandwidth. The timeline from the device logs:

| Time | Event |
|---|---|
| 11:56 | Technician flow starts; device enrols in Intune |
| 12:00 | Restart by `CloudExperienceHostBroker` for the hybrid domain join. Interrupts Office install attempt 1. |
| 12:02 | Intune shows Microsoft 365 Apps "Agent installation failed", then "Pending install" |
| 12:14 | Office install attempt 2 starts |
| 12:16 | Technician flow turns green and **Reseal** is clicked. Shutdown by `CloudExperienceHostBroker` (**Event 1074**). Interrupts attempt 2. |
| 12:16 | Click-to-Run fails at `INTEGRATE_INSTALL` / "Final Extensions Publishing" with **error 1115 (0x45B), "A system shutdown is in progress"** |
| User flow | ESP waits on "Apps (Identifying)"; Click-to-Run starts over as a reinstall |
| +1 h 37 m | ESP deployment state: Failure (timeout while Office was still installing) |

Evidence checked:

- **Intune app install timeline:** Office was the only blocking app that did not finish.
- **Autopilot device properties:** ESP deployment state Failure, with the total time.
- **Click-to-Run logs:** downloads from the Office CDN completed; the failure happened during the final install step when the shutdown began.
- **System log, Event 1074:** both the 12:00 restart and the 12:16 shutdown were started by Windows setup (`CloudExperienceHostBroker.exe`). The 12:16 shutdown lines up with the Reseal click.

Ruled out:

- Bandwidth (the test used a fast connection).
- Intune Management Extension "Failed to get AAD token" entries for `defaultuser0`, which are expected during setup.
- A missing `EnrollmentStatusTracking` key, which is expected because the built-in Office app is not installed by the Intune Management Extension.

## Root cause

The built-in Microsoft 365 Apps app is not reliably tracked by the ESP during pre-provisioning. Restarts in the technician flow (the hybrid join restart and the Reseal shutdown) interrupted the Office install, and the ESP went green and allowed Reseal before Office had actually finished. In the user flow, Office started over and ran past the ESP timeout.

## Resolution

Deploy Microsoft 365 Apps as a **Win32 app** instead of the built-in app:

1. Build a Win32 package with the Office Deployment Tool (`setup.exe`) and the configuration XML exported from the Microsoft 365 Apps admin centre (config.office.com), keeping the current channel and language settings.
2. Add a detection rule, for example file `C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE` exists, or the Click-to-Run registry configuration.
3. Set restart behaviour to **No specific action** so the package never triggers a restart during the ESP.
4. Put the Win32 package on the **ESP blocking list** in place of the built-in app, and unassign or retire the built-in app so both do not install.
5. Review the ESP timeout so it allows a full Office install on the slowest connection.
6. Target an Autopilot device group rather than All devices, so editing the app does not push installs to existing devices.
7. Re-test on a fast connection first, then on a slower one.

**Why this works:** with a Win32 app, the Intune Management Extension runs the installer, waits for it to exit, and runs the detection rule. It reports Installed only when detection passes, and the ESP tracks that status. If a restart interrupts the install, detection fails and the install runs again, so the ESP cannot go green on a half-finished Office. The built-in app has no detection rule, and a restart in the middle breaks its status reporting. Microsoft also recommends deploying Microsoft 365 Apps as a Win32 app when it is tracked during the Autopilot ESP.

References:

- [Add Microsoft 365 Apps to Windows devices using Microsoft Intune](https://learn.microsoft.com/en-us/intune/app-management/deployment/add-microsoft-365-windows)
- [Windows Autopilot for pre-provisioned deployment](https://learn.microsoft.com/en-us/autopilot/pre-provision)

## Workaround

Until the Win32 package is in place, confirm Office has finished before clicking Reseal. Press **Shift+F10** on the green screen and check:

```bat
dir "C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
tasklist | findstr /i OfficeClickToRun
```

Reseal only when `WINWORD.EXE` exists and Click-to-Run is idle (no steady network or disk activity).

## Diagnostic commands

```bat
REM Who restarted or shut down the device (Event 1074)
wevtutil qe System /q:"*[System[(EventID=1074)]]" /f:text /c:5 /rd:true

REM Errors in a Click-to-Run log (Unicode, so pipe through type)
type "C:\Windows\Temp\<log name>.log" | findstr /i "error fail"

REM Autopilot and ESP diagnostics
mdmdiagnosticstool.exe -area Autopilot -cab C:\Temp\autopilot.cab
```

## Outcome

- Identified the exact restart events that broke the Office install, using Event 1074 and the Click-to-Run error 1115.
- Gave technicians a quick check to avoid the failure while the permanent fix was prepared.
- Recommended a packaging change that aligns ESP tracking with real install state and matches Microsoft's guidance for Autopilot.
