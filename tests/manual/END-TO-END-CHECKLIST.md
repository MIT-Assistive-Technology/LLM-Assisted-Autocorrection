# Manual End to End Checklist

Requires desktop Word and the installed template. Automated tests:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\Invoke-Tests.ps1
```

Use a disposable document and synthetic text. Valid Gemini credentials are
needed for correction; valid ElevenLabs credentials and voice ID for narration.
API use may incur cost. Never record keys. Mark each case **PASS**, **FAIL**, or
**N/A**; confirm Word stays responsive. Restore any changed configuration after
failure tests.

## Cases

Add or update cases when changes introduce user-visible behavior or new
edge cases.

| ID | Test | Expected |
|---|---|---|
| M01 | **Correction:** Enter `I can definately do this tomorow.` with Gemini configured. | Paragraph break is immediate; text is corrected. No narration. |
| M02 | **Narration:** In Correction + Narration mode, Enter `This is a short narration check.` | Corrected text is spoken once. |
| M03 | **Off:** Enter `This line must remain exactly as typed.` | No correction or narration; text unchanged. |
| M04 | **Unavailable credentials:** Cycle modes without speech config, then without Gemini. | Narration is skipped without speech config; no-Gemini mode stays Off. |
| M05 | **Already correct:** Enter `This sentence is already correct.` in Narration mode. | Text remains intact; accepted result is narrated once. |
| M06 | **Previously handled:** After correcting a line, place caret at its end and press Enter again. | Exact handled text is skipped; no correction or replay. Update this expectation if replay-on-Enter is intended. |
| M07 | **Mid-paragraph Enter:** Enter `I can definately finish this sentence.` after `finish`. | Only text before the split is corrected; following text is preserved. |
| M08 | **Selection / short input:** Press Enter with text selected; separately try empty and one-character paragraphs. | Selection is not replaced; empty/short text causes no error or stuck state. |
| M09 | **Whitespace / unusual text:** Submit `  I can definately do this.  `, `...?!`, and `x_///??`. | Spacing and document remain usable; provider rejection does not crash Word or leave work pending. |
| M10 | **Queue:** Submit two paragraphs quickly. | Results apply to the correct paragraphs; Word stays responsive. |
| M11 | **Edit while pending:** Edit or delete submitted text before the response. | Late response does not overwrite/recreate text. |
| M12 | **Cancel:** Press Escape during a pending request; retry a request afterward. | No stale correction or narration; subsequent request works. |
| M13 | **Gemini failure:** Use an invalid key or disconnect network, submit text, restore service, retry. | Error is reported; document remains intact and retry works. |
| M14 | **ElevenLabs failure:** In Narration mode, use invalid speech credentials, then restore and retry. | Correction remains usable; no alternate-provider fallback; valid retry can narrate. |
| M15 | **Narration queue:** Submit two paragraphs in Narration mode. | Each eligible result is spoken once, in order. |

Empty, multiline, and oversized provider replies are covered by
`tests/modPureLogicTests.bas`; reliable E2E testing requires a fake HTTP boundary.

## Run record

```text
Date / build / Word:
Credentials: Gemini yes/no; ElevenLabs + voice yes/no
Results: M01 PASS, M02 N/A (reason), ...
Failures:
```
