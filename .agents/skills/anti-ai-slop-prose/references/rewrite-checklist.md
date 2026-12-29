# Rewrite Checklist and Examples

Run this on every section before writing it to the `.docx`. A flagged phrase is
a prompt to check the sentence, not a reason for blind find-and-replace. The quoted
phrases are Indonesian and English samples; flag the equivalent pattern in any
language.

## 1. Patterns to flag

| Category | Pattern | Fix |
| :--- | :--- | :--- |
| Preamble | *"Dalam era digital / komputasi modern..."*, *"In today's fast-paced..."* | Delete; start at the constraint or fact |
| Preamble | *"Tidak dapat dipungkiri bahwa..."*, *"It is worth noting that..."* | State the fact |
| Transition spam | *"Selain itu"*, *"Lebih lanjut"*, *"Moreover"* on more than 1 in 5 sentences | Link through the subject |
| Empty intensifier | *"sangat penting"*, *"krusial"*, *"crucial"*, *"powerful"* | Give the consequence or cut |
| Wrap-up | *"Dengan demikian, dapat disimpulkan..."*, *"...berjalan lancar dan efisien"* | End at the last concrete point |
| Template bullet | `**Keamanan:** Memastikan...` repeated | Merge into paragraphs or a table |
| Hedge stacking | *"berperan penting dalam membantu memastikan"* | One exact verb |
| Fake contrast | *"bukan sekadar X, melainkan Y"*, *"not just X but Y"* | State Y |
| Reflex triplets | Three adjectives or items chosen for rhythm | Keep only what is true and distinct |
| Vague authority | *"para ahli sepakat"*, *"studies show"* | Name the source or cut |

## 2. Before and after

The examples are in English, but the fixes apply to any language. Write in the
language of the document and match the *move*, not the wording. Do not translate
phrases from these examples word for word; use what a fluent technical writer in
that language would write. Look for that language's own stock openers,
connectives, and intensifiers, including ones this checklist does not list.

The "Better" versions add technical detail to show the target density. In real
work, add detail only if it is given or verified (SKILL.md rule 5).

### Example A: UEFI mode and memory profiles

**Move:** replace praise words with what changes, and turn template bullets into
a causal paragraph.

**Slop:**
> In modern workstation builds, UEFI/BIOS configuration is absolutely crucial for optimal performance. Here are some important settings:
> - **UEFI Native Mode:** Disabling CSM is very important because it significantly speeds up booting and supports modern security features.
> - **XMP/EXPO Activation:** Enabling this profile ensures your RAM runs at maximum speed, dramatically boosting rendering performance.

**Better:**
> Disabling the Compatibility Support Module (CSM) makes the firmware boot in pure UEFI mode, without the legacy BIOS and Option ROM emulation layer. This mode is also a prerequisite for enabling Secure Boot. DDR5 modules initially run at a standard JEDEC profile, for example 4800 MT/s. A DDR5-6000 XMP or EXPO profile applies more aggressive timings and voltage, raising theoretical peak dual-channel bandwidth from 76.8 GB/s to 96 GB/s. Stability still needs testing because the profile exceeds the platform's baseline specification.

### Example B: hybrid CPU scheduling

**Move:** replace the dramatic problem-and-hero story with the mechanism and its
limit.

**Slop:**
> Older OS schedulers often struggle to optimally understand the difference between P-cores and E-cores. As a result, heavy tasks get assigned to slow E-cores. Fortunately, Intel Thread Director arrives as a revolutionary solution that comprehensively solves this problem.

**Better:**
> A scheduler that treats all logical cores as equal can place a compute-heavy thread on an E-core while a P-core sits idle. On Intel hybrid processors, Thread Director classifies thread behavior in hardware and gives the OS per-core performance and efficiency hints through the Hardware Feedback Interface. A scheduler that supports it uses these hints when choosing a core, but the placement decision remains with the OS.

## 3. Pre-save audit (all must pass)

1. **Opening:** Does each section open on a fact, claim, or constraint?
2. **Adjective:** Is every evaluative word backed by a number or mechanism?
3. **List:** Are bullets used only for sequences, checklists, or discrete items?
4. **Repetition:** Do consecutive sentences avoid the same opening connective?
5. **Grounding:** Is every figure, URL, and flag given, verified, or a stated assumption (never for URLs or results)?
6. **Fidelity:** When revising, are numbers, citations, and meaning unchanged?
7. **Layout:** After rendering, do table widths (`tblGrid`, `tcW`) fit the page without awkward wraps?
