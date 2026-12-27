---
name: install-local-build
description: Build and install LLMAutocorrect.dotm into the user's own Word and prove that Word loads it. Use whenever local changes to src/*.bas or installer/files should run in the user's Word ("install it", "update my local copy", "build and test"), and whenever the add-in does nothing in Word (Enter does not correct, no traces appear, "nothing happens").
---

# Install a local build in Word

Copying the template into STARTUP is not proof that it works. Word keeps a "Disabled Items" list of files
it blames for a crash or a bad startup, and silently skips them, **even after the file is replaced**.

## Steps

1. Word must be closed. If it is open, ask the user to save and close it. Never close or kill it for them.
2. Run, from the repo root:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .claude\skills\install-local-build\Install-Local.ps1
   ```

   It builds, copies the template and scripts, removes this template's entry from the Disabled Items list
   if there is one, then starts Word normally (minimized, for a few seconds) and checks that the template
   loaded from STARTUP. Tell the user Word will flash up briefly.
   - `-SkipBuild` installs the existing `dist` build.
   - `-CheckOnly` changes nothing; use it first when the user reports that nothing happens.
3. Only say it is installed and working if the script ends with `OK: Word loads the installed template.`
   If it reported that Word had disabled the template, tell the user.

4. STARTUP must hold only `LLMAutocorrect.dotm`. Keep backups in `%APPDATA%\LLMAutocorrect\backup`, never
   beside it: Word shows them as a second version. The script warns about extra copies.

## The Claude app sees a different registry

Processes started by the Claude desktop app get a private copy of `HKCU`. Deleting the Disabled Items entry
with `Remove-ItemProperty` or `reg delete` looks successful here while the user's Word still sees it, and a
Word started with `Start-Process` shares our copy, so it falsely passes. Always read and write this key, and
start Word for checks, through WMI, as the script does. If the user's screen and a check disagree, believe
the user.

To repair a Word that is already open: remove the entry through WMI, attach with
`[Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')`, call `AddIns.Add` on the STARTUP
template, and confirm `FindKey(13).Command` is `...EnterAndCorrectParagraph`.

## If it fails

- **Exit 2:** Word is open. See step 1.
- **"Word disabled the template again":** do not keep clearing the entry. Something in the template fails
  at startup; find that first.
- **"Did not load" with no disabled entry:** check that Word's `StartupPath` is the folder the script
  installs to, that the folder is a Trusted Location, and that macros are not blocked by policy.
- **By hand:** File > Options > Add-ins > Manage: Disabled Items > Go > select LLMAutocorrect.dotm >
  Enable, then restart Word.

## Testing a real correction

- `New-Object -ComObject Word.Application` starts Word with `/Automation`, which **does not load STARTUP
  add-ins**. "Can't run the specified macro" there says nothing about the user's Word.
- "Sorry, we couldn't find your file" from `AddIns.Add` on a file that exists means it is disabled.
- A test that loads `dist\LLMAutocorrect.dotm` directly checks the code, not the install. Remove the entry
  it leaves in Word's add-in list (the script does this).
- Quit test instances with `$word.Quit([ref]0)`. Do not kill them: a killed Word can look like a crash.
- A correction makes a real Gemini request and may play speech, so tell the user before running one.
  Delete the `Document1.trace.log` it creates only if the test created it.

## Version record

`%APPDATA%\LLMAutocorrect\VERSION` must not be lower than the latest GitHub release, or the updater
replaces the local build at the next sign-in. If it is lower, tell the user and ask before changing it.
