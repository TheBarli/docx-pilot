---
name: anti-ai-slop-prose
description: >-
  Editorial protocol for writing or revising analytical, technical, and academic
  prose in .docx documents without AI-slop tropes, filler, or boilerplate.
  Activate ONLY on explicit request, such as "pakai skill anti-ai-slop",
  "jangan AI slop", "biar nggak kayak tulisan AI", "tulis teknis/natural",
  "no AI clichés", or this skill's name. Do not apply to routine document edits.
---

# Anti-AI-Slop Prose Protocol (DOCX)

The goal is prose where every sentence gives the reader a fact, a cause, a
consequence, or a decision. A sentence that does none of these gets cut.

## Priority when rules conflict

1. Accuracy: never invent a fact to make a sentence sound concrete.
2. The user's instructions and any required template or rubric.
3. Meaning of the source text (when revising).
4. The style rules below.

## Core rules

### 1. Mechanism before adjective
- Cut intensifiers (*krusial, sangat penting, optimal, signifikan, komprehensif,
  holistik, mutakhir, vital, seamless, robust*) unless a number or mechanism
  backs them. Technical meanings stay: *signifikan* for a statistical test,
  *optimal* for a solved optimization, *robust* for a named robustness property.
- State what changes: latency, page faults, thread placement, failure mode.
- Name real structures, protocols, and flags (`EFI System Partition`, `MOK`,
  `schedutil`, `CR3`, `swappiness`, `cantSplit`) where they carry the argument.
  Do not add them as decoration.
- If you do not know the mechanism, narrow or delete the claim.

### 2. No throat-clearing, no wrap-up filler
- Open on the claim, constraint, or mechanism. No *"Dalam era..."*,
  *"Seiring berkembangnya..."*, or *"Pada bagian ini akan dibahas..."*.
- Stop when the argument ends. Write a conclusion only when the format or user
  requires one (skripsi, journal, report), and make it answer the stated problem.

### 3. Prose, lists, and tables
- Explain cause and effect in paragraphs, usually 3 to 5 sentences. Shorter is
  fine when the point is complete.
- Do not turn analysis into repeated `Bold lead-in: explanation` bullets.
- Use numbered lists for ordered procedures, checklists for verification items
  with pass criteria, and bullets for 3 or more independent items.
- Use tables for multi-attribute comparisons, partition layouts, resource
  budgets, and parameter mappings.

### 4. Rhythm and transitions
- Vary sentence length and openings. Do not open consecutive sentences or
  paragraphs with the same connective.
- Link sentences through the shared subject (*"Keterbatasan tabel partisi
  tersebut..."*) instead of *"Selain itu"* or *"Lebih lanjut"*.
- At most one em-dash per 2 to 3 paragraphs.

### 5. Grounding
Every specific claim must fall into one of these groups:

| Group | Treatment |
| :--- | :--- |
| Given by the user or source files | Use as is |
| Verified with a tool in this session | Cite where the document needs it |
| Engineering assumption (e.g. SMT enabled, VM count) | State it once, before using it |
| Unverified | Remove it, or flag it to the user |

URLs, benchmark results, and quotations can never be assumptions. Commands and
flags must be verified before they go into the document.

### 6. Language
Write in the language the user or document calls for, and apply every rule to
that language's equivalents. Follow its own conventions for punctuation,
paragraphing, and technical terms. For Indonesian, keep technical terms in
English (*scheduler*, *bandwidth*, *page fault*), italicized if the template or
academic style requires it.

### 7. DOCX restraint
- No emojis, ASCII art, arbitrary font colors, or bold scattered in body text.
  Bold headings, table headers, and a key term at first use when it helps.
- Follow the active preset (e.g. `clean-uniform.yaml`, `academic-id.yaml`).
- Make reference URLs real `<w:hyperlink>` relationships.

## Revising existing text
- Keep numbers, units, citations, quotations, terminology, and the author's
  claims unchanged.
- Do not add new technical content unless the user asks.
- Keep the document's existing styles and layout. Edit only the requested scope.
- If a claim looks wrong or unsupported, tell the user instead of silently
  rewriting it.

## Workflow

1. **Collect** requirements, constraints, and facts before drafting.
2. **Outline** each section by the question, mechanism, or trade-off it covers.
3. **Draft** directly.
4. **Audit** with [references/rewrite-checklist.md](./references/rewrite-checklist.md)
   and fix flagged sentences before writing the `.docx`.
5. **Build and inspect.** With `docx-pilot`: `compose_document` →
   `set_page_layout` → `update_styles` → `format_table_grid` →
   `clean_structure`, then `export_pdf(..., render_pngs=True)`. Check the pages
   for cramped tables, bad wraps, and formatting drift. For revisions, run only
   the steps the edit needs. Without `docx-pilot`, use the available DOCX tool,
   and say so if you could not render the pages.
6. **Report** assumptions made and claims left unverified, in the chat reply
   and not inside the document.
