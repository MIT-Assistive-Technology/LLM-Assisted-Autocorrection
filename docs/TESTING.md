# VBA Testing

## Run locally

Requirements:

- Windows with desktop Microsoft Word installed.
- Word's **Trust access to the VBA project object model** setting enabled.
- No Rubberduck or other third-party add-in.

From the repository root, run:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\Invoke-Tests.ps1
```

The script starts a hidden Word instance, imports the production `.bas` modules
and test module into a disposable document, runs the pure-logic tests, then closes
Word and removes its temporary import files. It exits with code 0 on success and
nonzero on failure. No credentials, model requests, or audio playback are used.

## Current coverage

`tests/modPureLogicTests.bas` exercises:

- Correction reply wrapper removal, trimming, and restoration of original
  leading/trailing spaces.
- Reply sanity checks for empty output, line breaks, and the length-change
  threshold.
- Common-prefix/suffix calculations used to limit Word range edits.
- Effective mode selection and transitions with/without correction and speech
  configuration.

The text and mode rules are in production modules, but the test harness and
assertions stay under `tests/`. `scripts/Build-Template.ps1` imports only `src/`,
so test code is never shipped in the template.

For manual Word/API/audio smoke tests, see the
[Manual End to End Checklist](../tests/manual/END-TO-END-CHECKLIST.md). Add or
update checklist cases when a change affects user-visible behavior, edge cases,
or regression coverage.

## Scope and limitations

These tests verify deterministic text and mode-rule functions only. They do not
exercise live Word range editing, Enter/request/timer sequencing, cancellation,
or narration playback. Those paths require Word interaction and/or provider
boundaries that can be replaced with fakes; for now, smoke-test them manually
with a disposable document and test credentials using the manual checklist.
Speech behavior should be tested with the configured ElevenLabs path; automated
pure-logic tests make no speech-provider requests.

When adding cases, extend `tests/modPureLogicTests.bas` and keep test inputs
small and non-sensitive. Keep pure rule functions free of Word object access,
network calls, and mutable module state so they remain deterministic.

## CI

Desktop Word is not available on standard GitHub-hosted runners. To run these
tests automatically, use a secured Windows self-hosted runner with Word and the
required Trust Center setting. Do not expose a persistent Office runner to
untrusted pull-request code.
