# Handoff: spell-check exclusion for Zotero citations in Word

This file exists only on the `spellcheck-handoff` branch of John's fork. It is a handoff note from a Claude Code session on a Linux box (2026-12-13) to a session on John's Windows machine. **It must never reach an upstream PR.** The clean feature branch is `spellcheck-ignore-citations`, which does not contain this file.

## Goal

Add a per-document option to Zotero, "Exclude citations and bibliography from spell check", so Word stops flagging author names and titles inside Zotero citation and bibliography fields. Then get it accepted upstream.

## State when this was written

The code is written in two repositories and pushed to John's forks. **Nothing has been compiled or run.** The C++ was written on Linux with no compiler for it; the JavaScript only passed `node --check`. Treat every line as unverified.

| Half                    | Fork                                             | Branch                        | Commits              |
| ----------------------- | ------------------------------------------------ | ----------------------------- | -------------------- |
| Word add-in (this repo) | `johnobrien/zotero-word-for-windows-integration` | `spellcheck-ignore-citations` | `61c6c1e`, `0084348` |
| Zotero client           | `johnobrien/zotero`                              | `spellcheck-ignore-citations` | `9fcda57`            |

No upstream PR is open. No forum post has been made yet (see "Upstream process").

## Design

- **Storage.** A document pref `noProofing` (boolean) in the Zotero document data, next to `delayCitationUpdates` and friends. Absent or false means today's behaviour. The XML serializer drops falsy prefs, which is why the stored name is the negative.
- **Capability flag.** The add-in's `Application` sets `supportsNoProofing: true`. The client hides the checkbox and never calls the add-in unless that is set, so the Mac, LibreOffice and Google Docs plugins are unaffected.
- **Client side** (`chrome/content/zotero/xpcom/integration.js`, `bibliography.js`, `integration/integrationDocPrefs.xhtml`, `locale/en-US/zotero/integration.ftl`, `test/tests/integrationTest.js`):
  - Checkbox `#noProofing` in the Advanced Options of Document Preferences.
  - `Session.prototype.setNoProofing(updateExisting, fieldType)` calls `doc.setNoProofing(fieldType, noProofing, updateExisting)`.
  - Called with `updateExisting=false` at the end of `getSession` (every command gets a fresh add-in document object, so the flag must be re-sent each time).
  - Called with `updateExisting=true` from `setDocPrefs` when the value changed, using the OLD field type because a Field/Bookmark conversion has not happened yet at that point.
- **Add-in side** (`build/zoteroWinWordIntegration/`, `components/zoteroWinWordIntegration.mjs`):
  - `document_t.noProofing`, initialised false in `getDocument`.
  - New export `setNoProofing(document_t*, const wchar_t fieldType[], bool noProofing, bool updateExisting)` in `document.cpp`. It sets the flag and, when asked, walks `getFields()` and calls `put_NoProofing(-1 or 0)` on each field's `comContentRange`.
  - `setText()` in `field.cpp` calls `put_NoProofing(-1)` after writing, only when the flag is on. When the flag is off it makes no call, on purpose, so a user's own manual no-proofing formatting is not cleared on every update.
  - `Document.prototype.setNoProofing` in the `.mjs` wraps the export through js-ctypes.

## What to do, in order

1. **Confirm prerequisites with John**: Microsoft Office installed and activated; Zotero installed and signed in with a few items to cite. Install what is missing with `winget` (Visual Studio 2022 Build Tools with the C++ desktop workload and MFC, Git, Node). John approves the administrator prompts.
2. **Build the add-in**: `scripts\build_windows.cmd x64` (the README also describes the Visual Studio route and says `imports.h` may need to point at this machine's Office type libraries). Fix compile errors on the clean feature branch. The build copies the DLL into `install\`.
3. **Test the add-in half on its own, before touching the client.** The DLL can be driven directly: load it (for example Python `ctypes.WinDLL` or PowerShell P/Invoke; all exports are `__stdcall`, signatures in `zoteroWinWordIntegration.h`), open a Word document that already has Zotero citations and a bibliography, then call `getDocument(NULL, &doc)`, `setNoProofing(doc, L"Field", true, true)`, `complete(doc)`, `freeDocument(doc)`. Independently read the result through Word automation in PowerShell (`New-Object -ComObject Word.Application` or `GetActiveObject`): each Zotero field's `Result.NoProofing` should be -1, and 0 again after a call with `false`. Check the existing `.mjs` for the exact call order it uses around `getDocument`/`complete`.
4. **Build or patch a Zotero that runs the client branch.** This step was not researched from Linux. Start from Zotero's own docs (search for "Building the Zotero desktop app" on zotero.org/support/dev) and the client repo's `CLAUDE.md` and `app/README.md`. Known facts: the client pulls this add-in as a git submodule at `app/modules/zotero-word-for-windows-integration`; `app/build.sh` copies its `install/` directory to `<app>/integration/word-for-windows/` and renames the per-architecture DLL to `libzoteroWinWordIntegration.dll`; the `.mjs` loads the DLL from that path. The build scripts are shell scripts, so expect to need Git Bash or MSYS2. Point the submodule at the feature branch of the fork, or copy the changed files in.
5. **Run the client tests** for the new describe block: `test/runtests.sh -f -g "setDocPrefs" integration` (see the client repo's `CLAUDE.md`). They were never run.
6. **End-to-end test in Word** (next section).
7. **Report to John** with what passed, what failed and what changed. Do not open upstream PRs unless he says so in that session.

## End-to-end test plan

Use a document with at least three citations whose author names Word flags, plus a bibliography.

1. Checkbox is visible in Document Preferences under Advanced Options, unchecked by default.
2. Check it and click OK: squiggles disappear from every existing citation and the bibliography. Ordinary misspelled text outside citations is still flagged.
3. Insert a new citation: no squiggles on it.
4. Click Refresh, then change the citation style: still no squiggles, including the regenerated bibliography.
5. Uncheck it and click OK: squiggles return on all citations and the bibliography.
6. Insert a new citation while it is off: it IS spell-checked (this checks that new text does not inherit the flag).
7. Repeat steps 2 to 5 with "Store citation as bookmarks" enabled.
8. Toggle the spell-check option and the bookmarks option in the same dialog: the flag still ends up applied everywhere.
9. A footnote style (for example Chicago notes): citations in footnotes behave the same.
10. Save, close, reopen: the setting and the formatting persist.
11. A document created before this change opens and works with no prompt and no behaviour change.

John should eyeball the red underlines himself; automation can read `NoProofing` but not what Word draws.

## Known risks to check

- `put_NoProofing` may throw on protected or read-only ranges. It is not wrapped in its own try/catch, so a throw fails the whole `setText`. Decide whether to swallow it.
- In the Word 2013+ rich-text path of `setText`, `comContentRange` is not refreshed after the insert. The existing font reset uses the same range, so it is probably fine, but verify the flag covers the whole citation.
- `exportDocument` calls `setText` too, so exported placeholder text gets the flag when the option is on. Believed harmless.
- The sweep makes one cross-process call per field. Time it on a document with a few hundred citations.
- Unlinking citations leaves the flag on the resulting plain text.

## Rules for this work

- **Line endings.** The C++ sources are CRLF; the `.mjs` and the client files are LF. Keep them that way and check `git diff --stat` shows only the lines you meant to change.
- **Formatting.** Neither Zotero repo uses Prettier. Do not reformat files; match the surrounding style (tabs; see the client repo's `CLAUDE.md` "Code Style").
- **Built binaries.** `install\*.dll` are tracked. Do not commit rebuilt DLLs to the feature branch unless John decides to; ask the maintainers' preference in the PR instead.
- **Branches.** Code fixes go on `spellcheck-ignore-citations` (clean, PR-ready). This note lives only on `spellcheck-handoff`; after committing a fix on the clean branch, merge it into `spellcheck-handoff` if you keep working from there. Never force-push.
- **Outward-facing actions** (upstream PRs, forum posts, comments on zotero/* repositories) need John's explicit go-ahead in the current session.
- **How John likes to work**: numbered options when offering a choice; shell commands on one physical line; plain statements of what was verified and what was not.

## Upstream process

Zotero's `CONTRIBUTING.md` (client repo) says feature requests go to the Zotero Forums and developers open issues for agreed-upon changes. Almost all merged PRs in this repo are from Zotero's own developer. The plan is: John posts a proposal on the forums (drafted on 2026-12-13, not yet posted as far as this note knows; ask him), then PRs follow only if the maintainers are receptive. Expect them to ask about the Mac Word and LibreOffice plugins and about where the option should live.

A ribbon button was considered and dropped: it needs the binary `install\Zotero.dotm` edited in Word, and John chose the Document Preferences checkbox.
