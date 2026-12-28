---
trigger: model_decision
description: When editing, formatting, or inspecting a .docx with the word-docx MCP tools while the file may be open in Microsoft Word or LibreOffice Writer
---

# Live Word Mode Rule

1. **Backend is automatic.** The first line of every `word-docx` tool response shows `[backend: live]` or `[backend: headless]`. Never switch backends or set `WORD_BACKEND` yourself.
2. **When live:** content edits appear in the open Word / LibreOffice Writer window as tracked changes; formatting and layout edits are applied untracked. Each tool call is one undo step. Never close, save, or reopen the document. Never open, edit, or save a .docx that is open in Word or LibreOffice through python-docx, raw file writes, or shell commands. One-off scripts are allowed only if they call the word-docx tool functions (src.server) and nothing else, live in scratch/, and are never committed.
3. **Indices:** after any `mutate_element`, use the returned local outline for the next `[p:N]`. Do not reuse earlier indices. Re-read only if your target is not in the returned outline.
4. **Errors:** if a tool reports the file is read-only, protected, in Protected View, cloud-hosted, appears open but cannot be attached, or that Word / LibreOffice looks blocked by a dialog, follow `problem-resolve`: stop, relay the tool's message, wait.
5. **How-to:** for workflow, reading semantics, and error triage, use the `live-word-editing` skill.

