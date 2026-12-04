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
- **Nilai RM = lajur Q** (ESTIMATED TOTAL SPENT TO DATE (E)). Approved Budget tidak digunakan.
- **Skop**: YEAR ≤ 2025, STATUS = WIP atau For Closure. Diabaikan: vote siri C, Closed, Cancelled, dan nilai Q negatif.
- **Kategori (STATUS CAPEX + DETAILS)**:
  - *Capitalizing* — For Closure + DETAILS `Capitalization in Progress` → **boleh capitalize** (COV diterima).
  - *Waiting COV* — For Closure + DETAILS lain/kosong → belum boleh (COV belum diterima).
  - *WIP* — belum boleh (projek masih berjalan).
- **Kumpulan tahun**: ≤2021, 2022, 2023, 2024, 2025. Tinggi bar = RM.

## Tab D(iii) — CAPEX Movement by Vote Year (2024–2026)
Fail sama (NSCIPS Capex Schedule). Sheet: `MASTER 2026` (status terkini) + `A005-14-1 PS 2025` (CAPEX Closed/Cancelled sepanjang 2025). Capex Control List (`AOP 2026 CAPEX`) jika di-upload: vote yang tiada dalam schedule; KIV/defer → Cancel / Defer.
- **Skop**: 3 tahun vote terkini (2024, 2025, 2026), hanya CAPEX yang ada vote no. (termasuk siri C), Budgeted + Unbudgeted. **Special Project dibuang** (Control List: Special Project? = Yes). **Nilai RM = Approved Budget (A)**.
- **Kategori (STATUS CAPEX)**: *Capitalised* = Closed · *Waiting to capitalise* = For Closure · *WIP* = WIP + Pending Approval · *Cancel / Defer* = Cancelled / KIV / Defer.
- Jadual slaid: RM (bilangan) · % daripada jumlah tahun. Nota: CAPEX 2024 yang Closed dalam 2024 sendiri perlukan sheet PS 2024.

Download PowerPoint mengandungi semua slaid yang datanya ada (D(i) perlukan fail 1+2; D(ii) & D(iii) perlukan fail 3).
