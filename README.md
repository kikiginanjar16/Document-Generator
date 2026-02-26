# Contract Document Generator (FastAPI + OpenAI + DOCX)

Generate dokumen legal Indonesia (PKS/Contract, MoU, Side Letter, Addendum, NDA, LOI, SOW, SPK/PO) dalam format **JSON** dan **DOCX**.

## Features
- Native Word multi-level numbering untuk klausul:
  - Level 0 (Ayat): `(1), (2), (3)...`
  - Level 1 (Huruf): `(a), (b), (c)...`
  - Level 2 (Angka): `1), 2), 3)...`
- Auto-repair 1x jika bagian/pasal wajib belum lengkap.
- Backward compatible dengan format legacy `subarticles`.
- OpenAPI/Swagger docs tersedia di `/docs`.

## Endpoints
- `GET /doc-types`
- `POST /docs/{doc_type}/json` -> generate draft JSON
- `POST /docs/{doc_type}/docx` -> generate DOCX (`response_type=file|buffer`)

## Supported `doc_type`
- `contract_pks` -> Kontrak / PKS
- `mou` -> Memorandum of Understanding
- `side_letter` -> Side Letter
- `addendum` -> Addendum / Amandemen
- `nda` -> Non-Disclosure Agreement
- `loi` -> Letter of Intent
- `sow` -> Statement of Work
- `spk_po` -> Surat Perintah Kerja / Purchase Order

## API Docs
Setelah server jalan:
- Swagger UI: `http://127.0.0.1:8000/docs`
- OpenAPI JSON: `http://127.0.0.1:8000/openapi.json`

## Request Body (ringkas)
Body utama untuk endpoint `POST /docs/{doc_type}/json` dan `POST /docs/{doc_type}/docx`:

```json
{
  "meta": {
    "title": "PERJANJIAN KERJA SAMA",
    "number": "001/PKS/II/2026",
    "date": "2026-02-26",
    "city": "Jakarta",
    "language": "id"
  },
  "parties": {
    "pihak1": {
      "name": "PT Alpha Indonesia",
      "address": "Jl. Sudirman No. 1, Jakarta",
      "representative": "Andi Pratama",
      "position": "Direktur Utama"
    },
    "pihak2": {
      "name": "PT Beta Solusi Digital",
      "address": "Jl. Gatot Subroto No. 10, Jakarta",
      "representative": "Sinta Maharani",
      "position": "Direktur"
    }
  },
  "business_context": {
    "scope": "Pengembangan dan operasional sistem CRM",
    "revenue_share": "60:40",
    "term": "24 bulan",
    "confidentiality": true,
    "dispute": "BANI Jakarta",
    "exclusivity": false,
    "notes": "Termasuk masa transisi 30 hari",
    "sla": "Respon insiden kritikal maksimal 2 jam"
  },
  "extra": {
    "deliverables": ["Analisis kebutuhan", "Implementasi", "Maintenance"],
    "payment_terms": "Termin bulanan"
  }
}
```

Catatan: `business_context` bersifat dinamis, jadi selain field standar di atas Anda bisa menambahkan atribut lain sesuai kebutuhan.

## JSON `articles[]` Notes
Struktur rekomendasi untuk multi-level numbering:

```json
{
  "no": 3,
  "title": "Hak dan Kewajiban",
  "body": ["..."],
  "clauses": [
    {
      "text": "PIHAK PERTAMA berkewajiban ...",
      "items": [
        {
          "text": "Menyiapkan akses sistem ...",
          "items": [
            {"text": "Akses diberikan maksimal 3 hari kerja."},
            {"text": "Akses mencakup staging dan production."}
          ]
        },
        {"text": "Memberikan dukungan teknis ..."}
      ]
    },
    {"text": "PIHAK KEDUA berkewajiban ..."}
  ],
  "items": ["opsional list standar Word"]
}
```

Legacy format tetap didukung:

```json
{"subarticles": ["Ayat 1 ...", "Ayat 2 ..."]}
```

## Run (Local)
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

cp .env.example .env
# isi OPENAI_API_KEY
# .env dibaca otomatis via python-dotenv

uvicorn main:app --reload --port 8000
```

## Run (Docker)
```bash
cp .env.example .env
# isi OPENAI_API_KEY
docker compose up --build
```

## Example Calls
Generate JSON draft:

```bash
curl -X POST "http://127.0.0.1:8000/docs/contract_pks/json" \
  -H "Content-Type: application/json" \
  -d @example.json
```

Generate DOCX:

```bash
curl -X POST "http://127.0.0.1:8000/docs/contract_pks/docx" \
  -H "Content-Type: application/json" \
  -d @example.json \
  --output pks.docx
```

Generate DOCX sebagai buffer (base64 JSON):

```bash
curl -X POST "http://127.0.0.1:8000/docs/contract_pks/docx?response_type=buffer" \
  -H "Content-Type: application/json" \
  -d @example.json
```

## Quickstart dengan `example.md`
`example.md` berisi contoh payload untuk beberapa tipe dokumen (PKS, MoU, Side Letter, dan struktur multilevel numbering).

Alur cepat:
1. Ambil salah satu JSON request dari `example.md`.
2. Simpan jadi file `example.json`.
3. Panggil endpoint JSON dulu untuk cek struktur hasil:
   ```bash
   curl -X POST "http://127.0.0.1:8000/docs/contract_pks/json" \
     -H "Content-Type: application/json" \
     -d @example.json
   ```
4. Jika sudah sesuai, generate DOCX:
   ```bash
   curl -X POST "http://127.0.0.1:8000/docs/contract_pks/docx" \
     -H "Content-Type: application/json" \
     -d @example.json \
     --output hasil.docx
   ```

## Troubleshooting
- `OPENAI_API_KEY belum diset`:
  pastikan `.env` terisi dan variabel `OPENAI_API_KEY` valid.
- `doc_type tidak dikenal`:
  gunakan salah satu nilai di section **Supported `doc_type`** atau cek `GET /doc-types`.
- Output pasal terasa kurang lengkap:
  kirim konteks lebih spesifik di `business_context`/`extra` (scope, term, deliverables, payment terms, dll).
- Gagal buka hasil DOCX:
  pastikan response endpoint `/docx` disimpan sebagai file `.docx` (pakai `--output nama.docx`).

## Environment Variables
- `OPENAI_API_KEY` (required)
- `OPENAI_MODEL` (optional, default `gpt-4.1-mini`)
- `OPENAI_TEMPERATURE` (optional, default `0.35`)
- `OUT_DIR` (optional, default `./out`)
- `PORT` (optional, default `8000`)

## Disclaimer
Template ini adalah alat bantu otomasi dan bukan pengganti legal review profesional.
