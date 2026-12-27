# Changelog

## Unreleased
- New: math stays as typed in the document but is read aloud in words, with "times" for implied multiplication: `A+nd-2x` is spoken as "A plus n times d minus two times x". The model returns a `<written>` and a `<spoken>` version of each line, and only the spoken one goes to the speech provider.
- A custom correction prompt that asks for a single line still works; that line is used for both. To get the new behavior with a custom prompt, choose "Use default" on the settings page or add the same tags to your prompt.

## 0.3.2
- New: the "Change LLM Autocorrect Keys" desktop shortcut is now "LLM Autocorrect Settings" and opens a settings page. Existing shortcuts are renamed at the first sign-in after the update. Up and Down move through the settings, Enter edits the selected one, Esc closes. Each change is saved on its own, and a new API key is tested before it is saved. Trace logging can be turned on and off here too.
- New: the correction prompt can be changed on the settings page (`CORRECTION_PROMPT` in config.ini; blank uses the default).
- Changed: the default prompt now also tells the model not to add or rearrange words, and to leave math expressions, variable names, and symbols exactly as typed.
- Removed: the check that rejected a correction for changing the text too much. Only replies that are empty or add line breaks are rejected now.
- Changed: trace logging is now automatic. Every corrected line's trace is saved to `%APPDATA%\LLMAutocorrect\traces\<document name>.trace.log` as it finishes. The `!!!` and `@@@` commands, the "Trace on" status, and the spoken "Logged trace." / "Trace on" / "Trace off" are removed; typing `!!!` or `@@@` is now ordinary text.
- Changed: traces are shorter. They keep the paragraph, the model request and response, the model output with a timestamp, the result, and the speech status.
- Changed: a trace file past 5 MB is renamed to `<document name>.trace.1.log` (replacing the previous one) and a new file is started, instead of logging stopping.
- Changed: the setting is now `TRACE=off` in config.ini; `TRACE_COMMANDS=off` still works.

## 0.3.1
- Fixed: Gemini sonification temporarily removed due to shorter wait times.

## 0.3.0
- New: support for parallel typing when autocorrection or narration of previous paragraph is active.
- Fixed: narration audio from being abruptly cut off
- Fixed: ping sonification on Enter key press plays during narration.

## 0.2.1
- Fixed: the same words typed on a new line are now corrected (and narrated) like any other line. Skipping an unchanged line on Enter now depends on where the line is in the document as well as its text, so it only applies to pressing Enter again on a line you have not changed.
- New: trace logging. Type `!!!` on a line of its own and press Enter to save the full trace of the previous line (the paragraph, the model request and reply, the checks, the speech call). Type `@@@` to save every line's trace until you type `@@@` again; this is spoken ("Trace on" / "Trace off") and shown in the status bar, and it is off again when Word restarts. The marker lines stay in the document. Traces are added to `%APPDATA%\LLMAutocorrect\traces\<document name>.trace.log` (one file per document, never deleted automatically) and contain your document text but never an API key; the new "LLM Autocorrect Traces" desktop shortcut opens that folder. `!!!` is spoken as "Logged trace." Gemini's encrypted `thought_signature` value is shortened to a length note in traces. `TRACE_COMMANDS=off` in config.ini turns the commands and the recording off (default on).
- New: Cartesia can be used instead of ElevenLabs for speech. Set `TTS_PROVIDER=cartesia` in config.ini and add `CARTESIA_API_KEY` and `CARTESIA_VOICE_ID`; the key-change shortcut now asks for these too. ElevenLabs stays the default.

## 0.2.0
- New: Enter plays a short confirmation ping, and a low hum plays while a correction is waiting on the model (it stops when the reply arrives). The hum stays off in Off mode.
- New: Esc cancels a correction that is waiting on the model, and stops speech that is playing. The text is left as typed.
- Pressing Enter on a paragraph that has not changed since it was last corrected no longer calls the model or reads it aloud. The list is kept per Word session.
- In Correction + Narration mode, error messages are also read aloud (the details line is not). Failures after the reply arrives (unreadable reply, document would not take the edit) use the same plain wording as other errors.
- A reply that changes the text too much is now skipped silently and recorded in debug.log, with no dialog.
- Faster mode switching: the spoken mode announcements are saved after the first time (in %APPDATA%\LLMAutocorrect\cache) and play without blocking, so pressing the ` key quickly no longer waits on the voice.
- New: the key-change shortcut also sets the Gemini model (GEMINI_MODEL, default gemini-3-flash-preview) and reasoning effort (GEMINI_REASONING: minimal, low, medium or high; default minimal). Word reads them on each request.
- Clearer errors: failures are explained in one plain sentence (bad key, out of credit, rate limit, overload, no internet, timeout). Shown in the dialog with the provider's own message below; full details stay in debug.log.
- Faster corrections: Gemini requests now set reasoning_effort to minimal, which roughly halved response time in testing.
- New: "Change LLM Autocorrect Keys" desktop shortcut (Set-Keys.ps1). Shows the saved keys masked, keeps any value you leave blank, tests the new keys before saving, and does not need Word closed or a reinstall.
- New: the ` key cycles Correction, Correction + Narration and Off. The mode shows in Word's status bar for a couple of seconds (on Enter and when it changes) and is spoken when ElevenLabs is available. With no Gemini key only Off is available; without ElevenLabs configured, Narrate is skipped.
- Debug timing log at %APPDATA%\LLMAutocorrect\debug.log (one line per step of each Enter).
- Paragraph correction: connect timeout raised from 5 s to 10 s. A failed request now reports how long it ran before failing, so a WinHTTP timeout (error -2147012894) can be traced to its phase.

## 0.1.7
- Fix: the installer failed with "Register-ScheduledTask : The parameter is incorrect" (UserId) on machines where the computer name and user name are the same or the account name is otherwise ambiguous. The update task now uses the fully qualified account name (for example `PC\user`).

## 0.1.6
- First version of ElevenLabs TTS has been integrated into the autocorrection pipeline. After the text is edited, the changed line will be read aloud. Currently uses a default British voice.

## 0.1.5
- Installer asks only for the Gemini key ("Please enter your Gemini API key (required):"); the OpenAI prompt and the intro text are gone. Other providers' keys can be added to config.ini by hand.

## 0.1.4
- Installer now requires the Gemini key (the default model's provider) and refuses to install without it, instead of accepting a key for a provider the model does not use.

## 0.1.3
- Fix: Enter did nothing in 0.1.2 (and in the build before it). A template built on a machine that already had it installed got an empty macro table, so the key was bound to nothing. The build now unloads the installed copy, binds the bare macro name so Word records the macro, and fails if the key map and macro table disagree. **Do not use 0.1.2.**

## 0.1.2
- Fix: the key binding could point at a different loaded copy of the template (for example the installed one) and do nothing. The build now names its own VBA project (`AutocorrectMacros`) and binds the macro with that name.

## 0.1.1
- Re-release to exercise the auto-updater (no functional change).

## 0.1.0
- Model is one constant (`MODEL_NAME`); provider and key are inferred from it. Default is `gemini-3-flash-preview`, with a new prompt.
- Add modCorrectParagraph (whole-paragraph correction with minimal-diff write-back); Enter is bound to it.
- Release structure around the OpenAI paragraph-correction macro: installer, config.ini key storage, and self-updater.
