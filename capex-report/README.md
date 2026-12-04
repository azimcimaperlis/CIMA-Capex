# CAPEX Progress Dashboard — BK Plant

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
- **Completed**: ditanda manual di dashboard (disimpan dalam browser).
- **Tender**: selainnya (termasuk CAPEX yang tiada dalam tracker).

## Tab D(ii) — CAPEX 2025 & ke bawah yang belum tutup
Fail ke-3: **NSCIPS Capex Schedule** — sheet `MASTER 2026` (dibaca sheet ini sahaja).
- **Skop**: YEAR ≤ 2025, STATUS = WIP atau For Closure. Diabaikan: vote siri C (vote 2026), Closed, Cancelled, dan baris Approved (A) = 0 (cth. 0000 Capex General).
- **Pecahan For Closure ikut lajur DETAILS**:
  - *Capitalization in Progress* → COV sudah diterima, Finance sedang capitalize.
  - *COV, Pending COV, GRN/Closing, Invoice Finalization, Pending Installation* → Waiting COV (COV belum diterima daripada user).
  - *Kosong* → No COV: user kata boleh tutup tetapi borang COV belum dihantar ke Finance.
- **Kumpulan tahun**: ≤2021, 2022, 2023, 2024, 2025.
- **Approved** = (A). **Spent %** = (E) Estimated Total Spent (spent + commitment) ÷ (A).
- Download PowerPoint mengandungi kedua-dua slaid jika ketiga-tiga fail dimuat naik.
