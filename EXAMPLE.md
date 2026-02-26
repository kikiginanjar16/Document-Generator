# EXAMPLE.md

## Contract Document Generator -- Sample Requests & Outputs

Dokumen ini berisi contoh payload JSON dan gambaran struktur output
untuk berbagai tipe dokumen pada Contract DocGen (v4).

------------------------------------------------------------------------

# 1️⃣ CONTOH -- PKS (Kontrak Kerja Sama)

## Request JSON

``` json
{
  "meta": {
    "title": "PERJANJIAN KERJA SAMA",
    "number": "001/PKS/III/2026",
    "date": "1 Maret 2026",
    "city": "Jakarta"
  },
  "parties": {
    "pihak1": {
      "name": "PT Alpha Digital",
      "address": "Jakarta",
      "representative": "Budi Santoso",
      "position": "Direktur Utama"
    },
    "pihak2": {
      "name": "PT Beta Teknologi",
      "address": "Bandung",
      "representative": "Andi Wijaya",
      "position": "Direktur"
    }
  },
  "business_context": {
    "scope": "Pengembangan platform SaaS bersama",
    "revenue_share": "60% : 40%",
    "term": "2 tahun",
    "confidentiality": true,
    "dispute": "Musyawarah, jika gagal melalui arbitrase"
  }
}
```

## Struktur Output (Ringkas)

-   Opening
-   PASAL I -- Maksud dan Tujuan
-   PASAL II -- Ruang Lingkup
-   PASAL III -- Hak dan Kewajiban
    -   (1) PIHAK PERTAMA berkewajiban ...

        -   (a) Menyediakan infrastruktur ...

            -   1)  Infrastruktur cloud ...
-   PASAL IV -- Bagi Hasil
-   PASAL V -- Kerahasiaan
-   PASAL VI -- Penyelesaian Sengketa
-   Closing

------------------------------------------------------------------------

# 2️⃣ CONTOH -- MoU

## Request JSON

``` json
{
  "meta": {
    "title": "MEMORANDUM OF UNDERSTANDING",
    "number": "001/MOU/III/2026"
  },
  "parties": {
    "pihak1": {
      "name": "PT Alpha Digital",
      "address": "Jakarta",
      "representative": "Budi Santoso",
      "position": "Direktur Utama"
    },
    "pihak2": {
      "name": "PT Gamma Inovasi",
      "address": "Surabaya",
      "representative": "Rina Hartati",
      "position": "Direktur"
    }
  },
  "business_context": {
    "scope": "Eksplorasi kolaborasi teknologi AI",
    "term": "12 bulan",
    "confidentiality": true
  }
}
```

Output akan memuat: - Latar Belakang - Maksud dan Tujuan - Ruang
Lingkup - Prinsip Kerja Sama - Ketentuan Non-Mengikat - Kerahasiaan
(Binding) - Jangka Waktu - Penutup

------------------------------------------------------------------------

# 3️⃣ CONTOH -- Side Letter

## Request JSON

``` json
{
  "meta": {
    "title": "SIDE LETTER",
    "number": "SL-01/III/2026"
  },
  "parties": {
    "pihak1": {
      "name": "PT Alpha Digital",
      "address": "Jakarta",
      "representative": "Budi Santoso",
      "position": "Direktur Utama"
    },
    "pihak2": {
      "name": "PT Beta Teknologi",
      "address": "Bandung",
      "representative": "Andi Wijaya",
      "position": "Direktur"
    }
  },
  "side_letter": {
    "main_agreement_number": "001/PKS/I/2026",
    "main_agreement_date": "1 Januari 2026",
    "amend_points": [
      {
        "ref": "Pasal 4 ayat (2)",
        "change": "Mengubah skema pembayaran menjadi 30/40/30."
      }
    ]
  }
}
```

Output akan: - Merujuk perjanjian utama - Menyebut klausul yang diubah -
Menyatakan ketentuan lain tetap berlaku

------------------------------------------------------------------------

# 4️⃣ CONTOH -- Multilevel Numbering (Native Word)

Contoh struktur JSON untuk menghasilkan:

(1) 

```{=html}
<!-- -->
```
(a) 

```{=html}
<!-- -->
```
1)  

``` json
{
  "articles": [
    {
      "no": 3,
      "title": "Hak dan Kewajiban",
      "clauses": [
        {
          "text": "PIHAK PERTAMA berkewajiban:",
          "items": [
            {
              "text": "Menyediakan sistem:",
              "items": [
                {"text": "Server produksi tersedia 99% uptime."},
                {"text": "Backup harian dilakukan otomatis."}
              ]
            },
            {
              "text": "Memberikan dukungan teknis."
            }
          ]
        }
      ]
    }
  ]
}
```

Renderer DOCX v4 akan menghasilkan numbering native Word, bukan manual
tab, sehingga rapi dan editable langsung di Microsoft Word.

------------------------------------------------------------------------

© Contract DocGen -- Example Documentation
