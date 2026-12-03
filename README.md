# PQP-Projek – Cara Guna

Input: **drawing (PDF)** + **BQ (Excel/PDF)**. Output: **PQP.docx (Word)** + **ITP.xlsx (Excel)**.

## Aliran
```
 docs/drawings/*.pdf          docs/BQ.xlsx
        |                          |
 [agent drawing-reader]     [agent bq-analyst]
        |                          |
        +-------------+------------+
                      |
          [skill /quality-plan]  -> PQP-draf.md + itp.json
                      |
             [agent qa-reviewer]  -> senarai isu, betulkan
                      |
              [code Python]
           /                 \
   output/PQP.docx      output/ITP.xlsx
```

## Struktur
```
PQP-Projek/
├── CLAUDE.md                        <- maklumat projek (isi dulu)
├── docs/
│   ├── BQ.xlsx                      <- BQ kontrak (termasuk Preliminaries)
│   ├── drawings/                    <- letak semua drawing PDF di sini
│   └── kontrak/                     <- (jika ada) Syarat Kontrak, Spesifikasi
├── output/                          <- semua hasil keluar di sini
├── scripts/                         <- CODE
│   ├── bq_extract.py                   BQ -> kumpul item ikut trade
│   ├── drawing_extract.py              drawing PDF -> imej + teks
│   ├── build_itp_xlsx.py               itp.json -> ITP.xlsx
│   └── build_pqp_docx.py               PQP-draf.md -> PQP.docx
└── .claude/
    ├── skills/quality-plan/SKILL.md <- SKILL: ketua aliran
    └── agents/
        ├── bq-analyst.md            <- AGENT: baca BQ
        ├── drawing-reader.md        <- AGENT: baca drawing
        └── qa-reviewer.md           <- AGENT: semak QA (baca sahaja)
```

## Persediaan (sekali sahaja)
```
py -3.12 -m pip install openpyxl python-docx pymupdf
```

## Langkah guna
1. Buka folder `PQP-Projek` dalam VS Code (File -> Open Folder).
2. Isi `CLAUDE.md`.
3. Letak BQ dalam `docs/`, dan drawing dalam `docs/drawings/`.
4. Buka panel Claude Code dan taip: `/quality-plan`
5. Claude akan jalankan semua langkah dan beri `output/PQP.docx` dan `output/ITP.xlsx`.
6. Buka Word dan isi semua teks merah `[PERLU SAHKAN]`.

## Boleh jalankan langkah satu per satu
- `Guna agent bq-analyst untuk baca BQ`
- `Guna agent drawing-reader untuk baca drawing`
- `Guna agent qa-reviewer untuk semak PQP`
- `py -3.12 scripts/build_pqp_docx.py` (jana semula Word selepas ubah draf)

## Borang ITP sebagai aplikasi telefon (PWA)
1. Workflow GitHub Actions menerbitkan folder `apps/borang-itp/` sebagai GitHub Pages apabila perubahan ke aplikasi digabungkan ke `main`. Setelah berjaya, buka **Settings → Pages** untuk pautan aplikasi.
2. Pada Android, pilih **Pasang aplikasi / Add to Home screen** daripada menu pelayar. Pada iPhone/iPad, buka pautan dalam Safari, tekan **Share**, kemudian **Add to Home Screen**.
3. Borang responsif untuk kegunaan tapak. Draf disimpan setempat dalam pelayar/peranti dan fail aplikasi boleh dicache untuk penggunaan luar talian selepas lawatan pertama.
4. Pilih **Tambah aktiviti daripada Lampiran A**, kemudian pilih trade dan aktiviti ITP Rev. 2. Kriteria penerimaan dan butiran rujukan, kekerapan, rekod serta titik pemeriksaan akan diisi daripada pustaka projek; kriteria dikunci dan penanda `[PERLU SAHKAN]` dikekalkan. Aktiviti sama boleh ditambah berulang untuk ruang berlainan.
5. Gunakan **Muat turun JSON** untuk menyimpan salinan. Import fail terdahulu melalui **Import JSON**; formatnya kekal serasi dengan `output/itp.json` dan `scripts/build_itp_xlsx.py`.

Penerbitan memerlukan GitHub Actions diaktifkan untuk repo. PWA ini tidak menghantar data borang ke pelayan. Letakkan JSON yang dimuat turun sebagai `output/itp.json` secara manual sebelum menjalankan penjana Excel.
