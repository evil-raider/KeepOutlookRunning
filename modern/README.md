# KeepOutlookRunning — classic Outlook 2024

This branch contains a native COM add-in for **classic Outlook for Windows**. The new Outlook does not support COM add-ins. Clicking the main window's X or using Alt+F4 minimizes that window; use Outlook's **File → Exit** to actually quit. Windows shutdown and direct WM_CLOSE requests are not intercepted. Enable Outlook's **Hide When Minimized** tray option if desired.

## Install on Windows 11

1. Download the matching `KeepOutlookRunning-x64.zip` or `KeepOutlookRunning-x86.zip` from a successful GitHub Actions run (Artifacts) or a GitHub Release. Match **Outlook's** bitness, not Windows': in Outlook see File → Office Account → About Outlook.
2. Close Outlook completely, including its tray process. Extract the zip. Open PowerShell as your normal user in the extracted directory and run:
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
   ```
   The script copies the DLL to `%LOCALAPPDATA%\KeepOutlookRunning\<arch>` and registers it only for the current user. No administrator elevation is needed. The DLL is unsigned; Windows may warn you. Only install builds you trust.
3. Start classic Outlook and check File → Options → Add-ins → COM Add-ins. If Outlook disabled the old version, check **File → Manage COM Add-ins** and **File → Options → Add-ins → Manage: Disabled Items**; re-enable the add-in if offered. A group policy can also block it.
4. Click X, restore Outlook, and check File → Exit and Windows shutdown. The add-in currently hooks the first visible, unowned Outlook-class window on Outlook's add-in thread; additional windows may behave normally.

To uninstall, close Outlook and run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall` from the same architecture package. This removes the new per-user registration and its installed files; older machine-wide registrations are not removed. Remove old installations separately if necessary.

## Diagnostics and limitations

- The old code overwrote a window procedure without removing it on disconnect and could select a window from another process. This is a plausible crash source, not proof of the specific cause of any disabled add-in.
- The new implementation uses a same-thread managed Win32 subclass and removes it when disconnected. Startup is lightweight; if Outlook's window is not visible yet it retries once a second for up to 60 seconds. Diagnostic messages go to `OutputDebugString` (view with DebugView). It does not read mail or access the network.
- Outlook can still disable any add-in after a crash, a failed load, slow behavior or policy. No automatic bypass of resiliency or destructive clearing of disabled-items entries is performed. Use Outlook's own controls and inspect the error in File → Manage COM Add-ins. Microsoft notes crashes and failed loads must be fixed: https://learn.microsoft.com/en-us/office/vba/outlook/concepts/getting-started/support-for-keeping-add-ins-enabled
- Multiple Outlook windows, different UI timing, third-party add-ins, and File → Exit must be tested with the actual Outlook build; CI uses a mock Win32 window, not Outlook.
- Switching from an old machine-wide installation can leave registry entries. If Outlook reports a load failure, remove the old installation using its original uninstaller, then reinstall the matching package. Don't delete unrelated resiliency keys.

## Build and release

Pushing to `outlook-2024-stability` builds x86 and x64 on GitHub Actions. Each job compiles a release DLL with the static MSVC runtime, runs a COM/window-lifecycle smoke test, exercises per-user registration, and uploads a zip plus SHA-256 file as an artifact. The GitHub-hosted runner does not need Outlook, MFC, ATL, or Office type libraries. The original project files remain for upstream synchronization; CI builds `modern/addin.cpp`, not the old Visual Studio solution or committed DLLs.

To publish a release after a successful Windows test, tag a commit on this branch with a `v` prefix and push the tag. The workflow verifies that the tag commit is an ancestor of the branch and publishes both packages to GitHub Releases. GitHub Actions must be enabled and permitted to create releases. Manual `workflow_dispatch` is available once the workflow exists on the default branch; branch pushes work immediately.

From a Visual Studio 2022 Developer Command Prompt, x64 or x86 as appropriate:
```bat
cl /nologo /std:c++17 /O2 /MT /EHsc /DUNICODE /D_UNICODE /LD modern\addin.cpp /link /DEF:modern\exports.def /OUT:KeepOutlookRunning.dll
```
