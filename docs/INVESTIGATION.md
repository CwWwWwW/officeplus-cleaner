# Sanitized investigation

Date: 2026-12-19 (Asia/Shanghai)

This report records what was directly observed on one Windows machine and what was inferred from artifacts. Machine name, account SID, Microsoft account data, and unrelated installed software were excluded before publication.

## Observed environment

| Item | Observation |
| --- | --- |
| Windows | Windows 11 Pro, build 26100 |
| Office | Microsoft Office Home 2024, Click-to-Run, x64 |
| Office version | `16.0.20625.20232` |
| OfficePLUS | `4.4.0.22563`, installed separately under `C:\Program Files\Microsoft OfficePLUS` |
| OfficePLUS service | `OfficePLUS Service`, automatic, ran as LocalSystem, image path under the OfficePLUS directory |
| Add-ins | `MSOfficePLUS` present for Word, Excel, and PowerPoint with `LoadBehavior=3` (load at application start) |
| Startup entries | No OfficePLUS Run/RunOnce value or scheduled task was found; the service and VSTO add-ins were the observed activation paths |
| User data | `%LOCALAPPDATA%\OfficePLUS`, including `webview2`, telemetry, and WebView cache directories |

## Authenticity check

Windows `Get-AuthenticodeSignature` returned `Valid` for the OfficePLUS uninstaller, service, Word/Excel/PowerPoint add-ins, and the three Office applications themselves. Signer subjects identified Microsoft Corporation. The release certificates were issued by Microsoft code-signing PCA 2024 and carried Microsoft time-stamp signatures.

The [official OfficePLUS About page](https://www.officeplus.cn/footerlinks/aboutus/) describes OfficePLUS as a Microsoft-produced office tool and says the site is operated by 成都艾斯莱德网络科技有限公司. A Microsoft Q&A answer also describes OfficePLUS as a paid template add-in distributed with Office installation/update flows.

Conclusion supported by the evidence:

- The observed OfficePLUS installation was a genuine Microsoft-signed component, not a renamed arbitrary executable or cracked Office build.
- File signatures establish signer integrity. They do not establish the source of a user's Office license, so that separate question was not used to label the installation as pirated.

## REA static findings

REA inspected the shipped managed assemblies without executing them or loading their dependencies through a CLR. Relevant artifact SHA-256 values were:

| Artifact | SHA-256 |
| --- | --- |
| `MSOPWordAddin.dll` | `d4006acfd1c92d75860476c815351a4bc3f7ab9f93a625a2b6ca343154ce423a` |
| `OfficePLUS.Client.AddIn.Common.dll` | `b1c511056b52b3edaa74e51af1624612096e38f79fbdfc794d8e7c2cee98c30a` |
| `MSOfficePLUSService.exe` | `5e05fb1cbdbc4a3664e088283ed09cf8baff1d041406f00389673fad63936fd3` |
| `Uninst.exe` | `45abe9fd1fe99e264f14153db99967dbbc5323fbeadabd16fbc814fd3defe825` |

Findings from managed metadata/CIL:

- `WordAddIn.ThisAddIn.ThisAddIn_Startup` calls `ExecuteTasksAtStartUp`.
- `ExecuteTasksAtStartUp` contains calls to `ShowNotificationForm` and `ShowTaskPane`; conditions around those calls were not fully reconstructed, so this is evidence of capability and an activation path, not proof that every launch displays a notification.
- The add-in metadata contains template/AI prompt enums and task-pane enums. Its web assets include `campaign`, `miniNotification`, `welcome`, `aboutPage`, `accountBind`, and AI/template pages.
- The service assembly contains `PostEventViewService` methods named `Start`, `PostEventViewLog`, `GetCrashLogs`, `GetRightClickLogs`, and `IsNeedCollectErrorEvent`.

These are static observations. REA did not establish runtime display frequency, server-side campaign selection, or user-specific telemetry contents.

## Start screen evidence

Before cleanup, per-application `DisableBootToOfficeStart` values were not present. Microsoft's [Office options documentation](https://support.microsoft.com/en-us/office/foundations-experiences/office-options-the-general-tab) says clearing "Show the start screen when [Program] starts" bypasses the Start screen. The Office group-policy mapping uses `HKCU\Software\Policies\Microsoft\Office\<version>\Common\General!DisableBootToOfficeStart`; per-application Options use the same value name.

The cleanup wrote `DisableBootToOfficeStart=1` to the global user policy and the Options keys of each installed Office application discovered in the registry.

## Reinstall path and its evidence boundary

Before cleanup, `HKLM\SOFTWARE\Microsoft\MSOfficePLUS` existed in the 64-bit registry view with values including `InstallVersion`, `InstallSuccess`, and `InstallState`. The office update service (`OfficeClickToRun.exe`) and its `OnlineInteraction` directory were present; community reports identify Click-to-Run as the delivery path for OfficePLUS in some regions.

A Microsoft Q&A thread records an accepted workaround: create `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` so Click-to-Run treats OfficePLUS as already handled. The page labels the linked original method as third-party, and the answer itself is community content.

REA opened `OfficeClickToRun.exe` and searched its native string inventory for `InstallSuccess`, `MSOfficePLUS`, `SilentUninstall`, `InstallState`, and `OnlineInteraction`. No literal matches were returned at that layer. That result does **not** prove the logic is absent: the strings may be encoded, constructed, compressed, or evaluated by a different component. It does mean this repository cannot claim an official binary-level confirmation of the marker check.

Accordingly, the script treats `InstallSuccess` as a documented best-effort guard. It does not disable Office updates or Microsoft domains.

## Cleanup and verification on the observed machine

Actions performed during the investigation:

1. Ran the signed OfficePLUS uninstaller from an elevated context. It removed the service, uninstall registration, machine add-ins, and user data, but left the program files locked by two temporary `Uninst000.exe`/`Uninst001.exe` UI processes created by earlier non-elevated launch attempts.
2. Terminated those two uninstaller processes created by the investigation, removed the verified OfficePLUS directory, removed the remaining HKCU add-in keys, and re-created the guard value.
3. Wrote the Office Start screen settings for Word, Excel, and PowerPoint.
4. Started and closed Word, Excel, and PowerPoint through COM. All three started successfully.

After a 20-second observation window:

- `C:\Program Files\Microsoft OfficePLUS` did not exist.
- The `OfficePLUS Service` did not exist.
- No `MSOfficePLUS` add-in key existed under the inspected Office application paths.
- `%LOCALAPPDATA%\OfficePLUS` did not exist.
- Click-to-Run `OnlineInteraction` contained no pending OfficePLUS payload.
- The three Office executables still had valid Microsoft signatures and version `16.0.20625.20232`.
- The guard value and Start screen values remained present.

This is a point-in-time verification, not proof that a future Microsoft distribution change cannot bypass the marker.

The cleanup actions above were performed during the investigation with a machine-specific elevated helper after inspecting the same paths and values now encoded in the public script. The generalized script was subsequently validated on the cleaned machine through the literal `irm '<url>' | iex` pipeline, its single `y/N` confirmation, automatic UAC, elevated re-download, and its test suite. OfficePLUS was intentionally not reinstalled to perform a second destructive integration run.

## Relationship to Microsoft product prompts

Microsoft's [in-product recommendations page](https://learn.microsoft.com/en-us/microsoft-365-apps/privacy/in-product-recommendations) says recommendations can promote products or services available to the user. Its [personalized offers page](https://support.microsoft.com/en-gb/privacy/personalized-offers-and-discounts-based-on-how-you-use-office) says turning personalization off reduces data use but the user may still see offers that are not based on that data.

The tool therefore hides the Start screen and removes OfficePLUS, but does not claim to eliminate every Microsoft upgrade reminder without disabling unrelated connected features or altering account settings.
