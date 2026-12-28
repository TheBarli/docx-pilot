# Anti-AI-Slop Rewrite Checklist & Examples

Run this audit on every section before passing content to `DocxEngine.compose_document`.

---

## 1. Banned Indonesian & English Slop Openers / Fillers

Delete or rewrite on sight:

| Category | Flagged Phrase / Pattern | Why It Reads as Slop | Surgical Fix |
| :--- | :--- | :--- | :--- |
| Preamble | *"Dalam era digital / komputasi modern saat ini..."* | Pure filler; adds zero technical information. | Delete and start with the system constraint or hardware spec. |
| Preamble | *"Tidak dapat dipungkiri bahwa..."* | Rhetorical padding. | State the fact directly. |
| Transition spam | *"Selain itu,"* / *"Lebih lanjut,"* / *"Di sisi lain,"* at >20% of sentence starts | Mechanical LLM cadence. | Link sentences using the actual subject/mechanism. |
| Empty intensifier | *"sangat penting / krusial / vital / optimal / signifikan"* | Evaluative fluff without metric or cause. | State the measurable consequence (e.g., *"mencegah VM exit overhead"*, *"mempercepat akses DMA"*). |
| Wrap-up cliché | *"Dengan demikian, dapat disimpulkan bahwa..."* / *"Hal ini memastikan sistem berjalan lancar dan efisien."* | Generic reassurance with no new content. | Stop after the last concrete technical point, or state the specific failure avoided. |
| Template bullet | `- **Keamanan:** Memastikan...` repeated 4–6 times | Classic ChatGPT listicle formatting. | Merge into 1–2 cohesive analytical paragraphs or a structured comparison table. |
| Hedge padding | *"berperan penting dalam membantu memastikan..."* | Triple-verb hedging. | Use one exact active verb (*"memverifikasi"*, *"mengalokasikan"*, *"memetakan"*). |

---

## 2. Before / After Examples

### Example A — Explaining UEFI Native Mode vs. CSM
- **Slop:**
  > Dalam perakitan PC workstation modern, konfigurasi UEFI/BIOS sangatlah krusial untuk memastikan performa optimal. Berikut adalah beberapa pengaturan penting yang harus dilakukan:
  > - **UEFI Native Mode:** Menonaktifkan CSM sangat penting karena mempercepat proses booting secara signifikan dan mendukung fitur keamanan modern.
  > - **Aktivasi XMP/EXPO:** Mengaktifkan profil memori ini memastikan RAM berjalan pada kecepatan maksimalnya sehingga performa rendering meningkat drastis.
- **Clean Analytical Prose:**
  > Penonaktifan *Compatibility Support Module* (CSM) agar firmware berjalan dalam *UEFI Native Mode* menghapus tahapan emulasi BIOS 16-bit (*real mode* dan *Option ROM* legacy) saat inisialisasi perangkat keras. Tanpa CSM, *DXE driver* langsung menginisialisasi perangkat PCIe NVMe secara paralel dan menjadi syarat wajib agar fitur *Secure Boot* dapat diaktifkan. Di sisi memori, modul DDR5 secara default melakukan *boot* pada profil standar JEDEC (4800 MT/s). Mengaktifkan profil XMP 3.0 atau AMD EXPO memuat tabel pewaktuan (*timing*) dan tegangan (misalnya DDR5-6000 pada 1.35 V) ke *memory controller* sehingga *bandwidth* memori meningkat dari ~76,8 GB/s menjadi ~96 GB/s pada konfigurasi *dual-channel*.

### Example B — Explaining Hybrid CPU Scheduling
- **Slop:**
  > Penjadwal OS lama sering mengalami kendala dalam memahami perbedaan antara P-core dan E-core secara optimal. Hal ini menyebabkan tugas berat justru dialokasikan ke E-core yang lambat. Untungnya, Intel Thread Director hadir sebagai solusi revolusioner yang bekerja sama dengan scheduler modern untuk mengatasi masalah ini secara komprehensif.
- **Clean Analytical Prose:**
  > Penjadwal (*scheduler*) pada kernel lama memperlakukan seluruh core logis secara simetris (*Symmetric Multiprocessing* / SMP datar) dengan asumsi setiap CPU memiliki kapabilitas instruksi dan kapasitas komputasi seragam. Pada arsitektur *hybrid* (8 P-core dan 16 E-core), asumsi ini keliru: OS hanya melihat nomor indeks core tanpa mengetahui rasio IPC, batas frekuensi turbo, maupun kondisi termal masing-masing kelas core, sehingga utas komputasi berat dapat ditempatkan pada E-core sementara P-core menganggur. Intel Thread Director (ITD) dan mekanisme AMD CPPC mengatasi celah ini melalui umpan balik telemetri perangkat keras (*Hardware Feedback Interface* / HFI) yang memperbarui skor kapabilitas performa dan efisiensi tiap core secara *real-time* berdasarkan kelas instruksi (misalnya beban vektor AVX/FP vs. proses latar belakang) untuk dibaca oleh scheduler OS modern.

---

## 3. Pre-Save Audit Questions (Must Pass All 6)

1. **First-sentence test:** Does the first sentence of every section contain a concrete technical fact, constraint, or mechanism (zero preamble)?
2. **Adjective test:** Could any *"penting / optimal / signifikan / krusial"* be replaced with *what actually happens* (e.g., latency, throughput, failure mode, register/flag)?
3. **Listicle test:** Are bullets used only for true sequences, checklists, or discrete specs—never for `**Topic:** sentence` filler?
4. **Repetition test:** Do any two consecutive sentences or bullets open with the exact same transition word?
5. **Visual/table test:** Is every table properly sized (`tblGrid` + `tcW` widths matching page width) so short codes/numbers don't awkwardly wrap across lines?
6. **Citation honesty test:** Is every URL, tool flag, and hardware figure in the document verified from actual tool output or explicitly marked as a stated design assumption?
