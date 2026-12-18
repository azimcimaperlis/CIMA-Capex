# CAPEX Progress Dashboard — Perlis (BK) & Bahau

Buka `index.html` (atau link GitHub Pages), upload 2 fail Excel, semak preview, klik **Download PowerPoint**.
Data diproses dalam browser sahaja — **jangan commit fail Excel ke repo ini (repo public).**

## Fail input
1. **CIMA Group – Capex Control List FY 2026** — sheet `MASTER CAPEX LIST`
2. **Perlis CAPEX Project Tracker 2026** — sheet `CAPEX PROJECT >500K`, `CAPEX PROJECT <500K`, `SHUTDOWN PROJECT 2027/2028`

## Peraturan analisa (`capex-logic.js`)
- **Skop**: Entity = `NSCI PS`, `Budgeted`, bukan Special Project + vote tambahan (default `C114`). Nilai = *Total Amount as per MP* (fallback AOP).
- **Padanan tracker**: ikut Vote No; jika vote salah tetapi tajuk sangat serupa dengan CAPEX lain dalam skop, dipadankan ikut tajuk (cth. OPC Migration C049 yang ditulis C050).
- **Business Case**: baris tracker di bawah seksyen *DIFFER/POSTPONE* → *Deferred*; MP status `Cancelled` → *Cancelled*; `Unbudgeted…` → *Reclassified → Unbudgeted*.
- **MP**: MP status bukan `Approved`.
- **Execution**: mana-mana baris tracker PO = ✓.
- **Completed**: STATUS CAPEX dalam Capex Schedule (MASTER) = For Closure / Closed (walaupun tiada dalam tracker), atau ditanda manual di dashboard.
- **Tender**: selainnya (termasuk CAPEX yang tiada dalam tracker).

## Tab D(ii) — CAPEX 2025 & ke bawah yang belum tutup
Fail ke-3: **NSCIPS Capex Schedule** — sheet `MASTER 2026` (status). Disemak dengan Capex Control List FY2024–FY2025 (label budgeted) dan Project Tracker (PO / deferral).
- **Nilai RM = lajur Q** (ESTIMATED TOTAL SPENT TO DATE (E)). Approved Budget tidak digunakan.
- **Skop**: YEAR ≤ 2025, STATUS = WIP atau For Closure, **Budgeted sahaja**. Label budgeted daripada Control List jika vote ada di situ (menang jika berbeza dengan Schedule), jika tidak ikut Schedule. Diabaikan: unbudgeted (termasuk `0000 Capex General`), Special Project, vote siri C, Closed, Cancelled, dan nilai Q negatif.
- **Kategori (STATUS CAPEX + DETAILS)**:
  - *Capitalizing* — For Closure + DETAILS `Capitalization in Progress` → **boleh capitalize** (COV diterima).
  - *Waiting COV* — For Closure + DETAILS lain/kosong → belum boleh (COV belum diterima).
  - *WIP* — belum boleh (projek masih berjalan).
- **Kumpulan tahun**: ≤2021, 2022, 2023, 2024, 2025. Tinggi bar = RM.

## Tab D(iii) — CAPEX Movement by Year 2024–2026 (soalan COO)
Upload: Capex Control List **FY2024, FY2025, FY2026** + NSCIPS Capex Schedule + Project Tracker.
- **Senarai CAPEX setiap tahun** = Control List FY itu, sheet entity (`NSCI PS- CAPEX LIST` / `NSCI PS - CAPEX LIST` / `NSCI PS`), hanya yang ada vote no. FY2026 tiada lajur vote → dipadankan dengan `MASTER CAPEX LIST`.
- **Budgeted sahaja** — Unbudgeted dibuang, kecuali vote tambahan dalam tetapan (cth. C114, sama seperti D(i)).
- **Jumlah sebenar** = semua CAPEX Budgeted FY itu yang ada vote no., termasuk yang tidak sampai diluluskan (MP Rejected / Cancelled / belum approved → Cancel / Defer), seperti Business Case dalam D(i). **Tidak dikira**: Special Project, baris tanpa vote.
- **Nilai RM = MP amount** (Control List).
- **Status**: Schedule `MASTER 2026`, jika tiada → `A005-14-1 PS 2025`. Project Tracker *Postpone / Differ* → Cancel / Defer. Approved tetapi tiada dalam Schedule → dianggap Closed (dipaparkan sebagai andaian).
- **Kategori**: *Capitalised* = Closed · *Waiting to capitalise* = For Closure · *WIP* = WIP + Pending Approval · *Cancel / Defer* = Cancelled / Rejected / belum approved / KIV / Defer / Postpone.
- Tanpa Control List tahun lepas, D(iii) guna Capex Schedule sahaja (Approved Budget, ikut tahun vote).

Download PowerPoint mengandungi semua slaid yang datanya ada (D(i) perlukan fail 1+2; D(ii) & D(iii) perlukan fail 3).

## Plant Bahau (NSCI NS)
Pilih **Bahau** di bar atas. Slaid sama dengan Perlis; tetapan & fail Tracker/Schedule disimpan berasingan per plant, Capex Control List dikongsi. Fail Tracker/Schedule masuk ke plant ikut formatnya.
- **Entity** = `NSCI NS`.
- **Bahau CAPEX Project Tracker** tiada lajur Vote No → dipadankan ke vote ikut tajuk (+ tag peralatan & nilai) dengan Control List + Status Report. Semak senarai padanan; betulkan dengan *Padanan Tracker manual* (`teks=vote; teks=-`).
- **Capex Status Report** (sheet `Summary`) menggantikan NSCIPS Capex Schedule. Status dipetakan: Approved & In Progress → WIP (Transfer Proposed → For Closure/Capitalizing; Transfer Done + baki WIP 0 → Closed); Completed & Closed (COV) → Closed / Capitalizing (ada baki WIP); Awaiting Approval → Pending Approval; Deleted/Deferred/To be deleted/Unutilized → Cancelled. Seksyen *Project Completed / Closed-20xx* & *Deleted* = senarai tahun lepas. Nilai D(ii) = Estimated Total Spent to Date (lajur O).
- **Budgeted / Unbudgeted = warna baris** Status Report: hijau = Budgeted, pink = Unbudgeted (sepadan dengan Control List). Keutamaan vote ≤2025: Control List FY2024/FY2025 → sheet `AOP 2026 CAPEX` (Control List FY2026) → warna baris.
- D(i): spend/komitmen dalam Status Report = ada PO (Execution).
