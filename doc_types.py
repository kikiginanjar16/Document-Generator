DOC_TYPES = {
  "contract_pks": {
    "label": "Kontrak / PKS",
    "binding_level": "binding",
    "must_have": [
      "Maksud dan Tujuan",
      "Ruang Lingkup",
      "Definisi (opsional jika perlu)",
      "Hak dan Kewajiban",
      "Biaya / Pembayaran / Bagi Hasil",
      "Jangka Waktu",
      "Kerahasiaan",
      "Kepemilikan HKI (jika ada IP/dev)",
      "Force Majeure",
      "Pengakhiran",
      "Ganti Rugi / Tanggung Jawab (ringkas)",
      "Penyelesaian Sengketa",
      "Ketentuan Lain-lain",
      "Penutup"
    ],
    "style": "Formal, detail, mengikat, minim ambiguitas."
  },

  "mou": {
    "label": "MoU",
    "binding_level": "mostly_non_binding",
    "must_have": [
      "Latar Belakang",
      "Maksud dan Tujuan",
      "Ruang Lingkup",
      "Prinsip Pelaksanaan",
      "Kerahasiaan (Binding)",
      "Jangka Waktu",
      "Ketentuan Non-Mengikat",
      "Koordinasi & PIC (opsional)",
      "Penyelesaian Perselisihan",
      "Penutup"
    ],
    "style": "High-level, kolaboratif, tegas non-binding kecuali klausul tertentu."
  },

  "side_letter": {
    "label": "Side Letter",
    "binding_level": "binding_amendment",
    "must_have": [
      "Rujukan Perjanjian Utama",
      "Perubahan / Penambahan Ketentuan",
      "Tanggal Berlaku",
      "Penegasan Ketentuan Lain Tetap",
      "Penutup"
    ],
    "style": "Sangat spesifik, merujuk perjanjian utama, sebut pasal/ayat/lampiran yang diubah."
  },

  "addendum": {
    "label": "Addendum / Amandemen",
    "binding_level": "binding_amendment",
    "must_have": [
      "Rujukan Perjanjian Utama",
      "Definisi (bila perlu)",
      "Perubahan Klausul (pasal demi pasal)",
      "Ketentuan Berlaku",
      "Penegasan Lain-lain Tetap",
      "Penutup"
    ],
    "style": "Format pasal, jelas sebelum-sesudah, override clause eksplisit."
  },

  "nda": {
    "label": "NDA (Perjanjian Kerahasiaan)",
    "binding_level": "binding",
    "must_have": [
      "Definisi Informasi Rahasia",
      "Tujuan Pengungkapan",
      "Kewajiban Penerima",
      "Pengecualian",
      "Jangka Waktu Kerahasiaan",
      "Pengembalian/Pemusnahan Informasi",
      "Pelanggaran & Upaya Hukum (ringkas)",
      "Hukum yang Berlaku & Sengketa",
      "Penutup"
    ],
    "style": "Ringkas tapi tegas, definisi dan pengecualian jelas."
  },

  "loi": {
    "label": "LOI (Letter of Intent)",
    "binding_level": "mixed",
    "must_have": [
      "Pernyataan Niat & Ringkasan Transaksi/Proyek",
      "Ruang Lingkup Diskusi",
      "Asumsi Komersial Utama (opsional)",
      "Kerahasiaan (Binding jika perlu)",
      "Eksklusivitas (opsional, jika diminta)",
      "Non-Binding (kecuali klausul tertentu)",
      "Jangka Waktu LOI",
      "Penutup"
    ],
    "style": "Semi formal, fokus niat dan batasan, non-binding dominan."
  },

  "sow": {
    "label": "SOW (Statement of Work)",
    "binding_level": "binding_attachment",
    "must_have": [
      "Latar Belakang & Referensi Kontrak Utama (jika ada)",
      "Ruang Lingkup Pekerjaan",
      "Deliverables",
      "Timeline & Milestone",
      "Kriteria Penerimaan (Acceptance Criteria)",
      "Peran & Tanggung Jawab",
      "Asumsi & Dependensi",
      "Perubahan Pekerjaan (Change Request)",
      "SLA/Support (opsional)",
      "Penutup"
    ],
    "style": "Teknis, terstruktur, bullet/list jelas, siap jadi lampiran kontrak."
  },

  "spk_po": {
    "label": "SPK / PO (Surat Perintah Kerja / Purchase Order)",
    "binding_level": "binding",
    "must_have": [
      "Identitas Para Pihak",
      "Objek Pekerjaan/Barang",
      "Nilai & Cara Pembayaran",
      "Jadwal Pelaksanaan/Pengiriman",
      "Syarat Penerimaan",
      "Denda/Keterlambatan (opsional tapi umum)",
      "Kerahasiaan (opsional)",
      "Penutup"
    ],
    "style": "Singkat, operasional, jelas nilai dan timeline."
  }
}
