---
name: anti-ai-slop-prose
description: >-
  Detailed editorial protocol for writing analytical, technical, and academic prose
  in .docx documents without AI-slop tropes, filler, or generic boilerplate.
  ONLY activate this skill when the user explicitly requests it (e.g., asking to
  avoid AI slop, write naturally/technically without AI clichés, or invoking this
  skill by name). Do not apply unprompted.
---

# Anti-AI-Slop Prose Protocol (DOCX Authoring)

## Activation Rule
Activate this skill **only when the user explicitly requests it** (for example: *"pakai skill anti-ai-slop"*, *"jangan AI slop"*, *"tulis teknis/natural tanpa gaya AI"*). Do not apply it automatically to routine document edits unless requested.

## Purpose
Eliminate recognizable LLM writing tics—hollow throat-clearing, bloated transitions, repetitive bullet-bold templates, vague superlatives, and fabricated authority—so technical reports, case-study exams, and engineering documentation read like work written by a sharp practitioner.

---

## Core Writing Rules

### 1. Mechanism Before Adjective
- **Ban empty intensifiers** unless backed by a measured quantity or mechanism: *krusial, sangat penting, optimal, signifikan, komprehensif, holistik, mutakhir, luar biasa, vital, seamless, robust*.
- **Replace evaluation with causality.** Instead of saying *"X meningkatkan performa secara signifikan"*, state *what changes* in the execution path (e.g., reduced context-switch latency, eliminated page faults, prevented thread migration to E-cores).
- **Name real primitives.** In OS, systems, or engineering documents, refer to concrete structures, protocols, flags, and numbers (`EFI System Partition`, `MOK`, `schedutil`, `ITD/HGS`, `CR3`, `pagefile`, `swappiness`, `cantSplit`) rather than abstract summaries.

### 2. Zero Throat-Clearing & Zero Wrap-Up Fluff
- **Start directly on the claim or mechanism.** Never open a document or section with *"Dalam era komputasi modern..."*, *"Seiring berkembangnya teknologi..."*, *"Perkembangan perangkat keras saat ini..."*, or *"Pada bagian ini akan dibahas..."*.
- **Stop when the argument ends.** Do not append synthetic summary paragraphs (*"Dengan demikian, dapat disimpulkan bahwa konfigurasi yang tepat..."*) at the end of every answer unless a dedicated summary section is explicitly requested.

### 3. Prose Over Listicle Spam
- **Do not flatten causal analysis into `Bold Lead-In: Explanation` bullets.** That pattern (`- **Performa:** ...`, `- **Keamanan:** ...`, `- **Stabilitas:** ...`) is the #1 fingerprint of AI-generated text.
- **Use full analytical paragraphs** (3–5 sentences each) to trace cause → effect → implication.
- **Reserve lists strictly for:**
  1. Ordered step-by-step procedures (`1 → 2 → 3`),
  2. Concrete verification checklists (e.g., burn-in test items with pass criteria),
  3. Discrete enumerations of 3+ independent items where prose would be harder to scan.
- **Reserve tables strictly for** multi-attribute comparisons, partition layouts, resource budgets, and parameter mappings.

### 4. Sentence Rhythm & Transition Hygiene
- **Vary sentence length and openings.** Do not start consecutive paragraphs or sentences with the same connective (*"Selain itu,"*, *"Lebih lanjut,"*, *"Oleh karena itu,"*, *"Di samping itu,"*, *"Hal ini memastikan..."*).
- **Keep transitions logical, not decorative.** Connect sentence B to sentence A through shared nouns/mechanisms (*"Keterbatasan tabel partisi tersebut berdampak langsung pada..."*) rather than generic glue words.
- **Limit em-dash (`—`) frequency.** Max 1 em-dash per 2–3 paragraphs; prefer commas, parentheses, or splitting into two crisp sentences.

### 5. Grounded Specs, Honest Assumptions, Zero Hallucination
- **Separate given facts from engineering assumptions.** When a case study omits a parameter (e.g., whether 8 P-cores include SMT/HT = 16 threads, or exact VM guest count), state the assumption cleanly once in plain terms before using it in calculations.
- **Cite only verified sources.** Every URL, benchmark number, command, or flag placed in a `.docx` must come from verified files or live tool output—never from memory or plausible extrapolation.

### 6. DOCX Structural Restraint (via `docx-pilot`)
- **No decorative clutter:** No emojis, no ASCII art boxes, no arbitrary font colors, no gratuitous bolding inside body sentences (bold only headings, table headers, and genuine key terms on first introduction when needed for scannability).
- **Respect the active preset** (e.g., `clean-uniform.yaml`, `academic-id.yaml`). Follow `compose_document` → `set_page_layout` → `update_styles` → `format_table_grid` → `clean_structure`.
- **Make source links clickable** using real `<w:hyperlink>` relationships rather than dead plain-text URLs when presenting references.

---

## Mandatory 5-Step Drafting & Audit Workflow

1. **Extract Constraints & Facts:** List every requirement, constraint, and verified fact from the prompt/sources before drafting a single sentence.
2. **Outline by Mechanism:** Map each section to *what mechanism/trade-off* it explains, choosing paragraph vs. table vs. checklist deliberately.
3. **Draft Direct Prose:** Write without preambles, filler adjectives, or bold-colon bullet templates.
4. **Slop Scrub Pass:** Audit the draft against [references/rewrite-checklist.md](./references/rewrite-checklist.md) and rewrite any flagged sentences before writing to `.docx`.
5. **Visual & Structural Check:** Build with `docx-pilot`, render via `export_pdf(..., render_pngs=True)`, and inspect the rendered pages for cramped tables, awkward line wraps, or formatting drift.
