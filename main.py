import os, json, uuid, pathlib, re, base64
from typing import Any, Dict, List, Optional, Tuple

from fastapi import FastAPI, HTTPException, Path, Query
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel, Field
from dotenv import load_dotenv

from openai import OpenAI
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from doc_types import DOC_TYPES

# Load env vars from .env for local development.
load_dotenv()

# ---------------- OpenAI ----------------
client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"))

SYSTEM_PROMPT = """
Kamu adalah legal drafter Indonesia.
Tulis dokumen sesuai tipe yang diminta dan data yang diberikan.
Gunakan Bahasa Indonesia baku, formal, konsisten istilah (Para Pihak, PIHAK PERTAMA/PIHAK KEDUA).
Jangan menyebut UU/pasal spesifik kecuali diminta eksplisit.
OUTPUT WAJIB JSON valid saja (tanpa markdown, tanpa komentar).
""".strip()

def build_user_prompt(doc_type: str, payload: Dict[str, Any], cfg: Dict[str, Any]) -> str:
    must_have = cfg["must_have"]
    binding_level = cfg["binding_level"]
    style = cfg["style"]

    return f"""
Tipe dokumen: {doc_type} ({cfg['label']})
Derajat pengikatan: {binding_level}
Gaya: {style}

DATA (JSON):
{json.dumps(payload, ensure_ascii=False)}

WAJIB MEMUAT BAGIAN/PASAL MINIMAL (urutkan logis):
{json.dumps(must_have, ensure_ascii=False)}

Khusus ketentuan pengikatan:
- Jika tipe MoU/LOI: tulis klausul "Non-Mengikat" yang tegas, namun Klausul Kerahasiaan (dan eksklusivitas bila diminta) bersifat mengikat.
- Jika tipe Side Letter/Addendum: dokumen harus merujuk Perjanjian Utama (nomor/tanggal) dan menyatakan klausul mana yang diubah/ditambah, serta "ketentuan lain tetap berlaku".

FORMAT OUTPUT (JSON):
{{
  "opening": "paragraf pembuka (1 paragraf)",
  "definitions": [{{"term":"...","meaning":"..."}}],
  "articles": [
    {{
      "no": 1,
      "title": "....",
      "body": ["paragraf 1", "paragraf 2"],

      "clauses": [
        {{
          "text": "Ayat (1) ...",
          "items": [
            {{
              "text": "Huruf (a) ...",
              "items": [
                {{"text": "Angka 1) ..."}},
                {{"text": "Angka 2) ..."}}
              ]
            }},
            {{"text": "Huruf (b) ..."}}
          ]
        }},
        {{"text": "Ayat (2) ..."}}
      ],

      "items": ["butir 1", "butir 2"]  // opsional: list bernomor standar Word
    }}
  ],
  "closing": "paragraf penutup (1 paragraf)",
  "binding_note": "opsional: catatan pengikatan (untuk MoU/LOI)"
}}

Catatan rendering:
- Field "clauses" dirender menjadi numbering native Word multi-level:
  Level 0: (1), (2), ...
  Level 1: (a), (b), ...
  Level 2: 1), 2), ...
- Field "items" (opsional) tetap menjadi List Number standar Word.

Aturan:
- Pastikan JSON valid.
- Jangan bikin pasal terlalu panjang, tapi tetap legal.
""".strip()

def build_repair_prompt(doc_type: str, cfg: Dict[str, Any], payload: Dict[str, Any], current: Dict[str, Any], missing: List[str]) -> str:
    return f"""
Kamu menerima JSON dokumen yang SUDAH ADA, tapi masih kurang bagian/pasal berikut:
{json.dumps(missing, ensure_ascii=False)}

Tugas:
- Tambahkan pasal/bagian yang kurang ke dalam field "articles" (atau "definitions" bila relevan).
- JANGAN menghapus/merombak pasal yang sudah ada.
- Pertahankan gaya sesuai tipe: {doc_type} ({cfg['label']}).
- Jika ada pasal yang sudah ada tapi judulnya beda sedikit, boleh dianggap terpenuhi dan tidak perlu duplikasi.

DATA (JSON) untuk konteks:
{json.dumps(payload, ensure_ascii=False)}

JSON SAAT INI:
{json.dumps(current, ensure_ascii=False)}

OUTPUT: Kembalikan JSON dokumen FINAL yang lengkap (JSON valid saja).
""".strip()

def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip().lower())

def validate_required_sections(cfg: Dict[str, Any], content: Dict[str, Any]) -> Tuple[bool, List[str]]:
    must_have = cfg.get("must_have") or []
    titles = [_norm(a.get("title","")) for a in (content.get("articles") or [])]
    joined = " ".join(titles)

    missing = []
    for req in must_have:
        if "opsional" in req.lower():
            continue
        key = _norm(req.split("(")[0])
        if key and key not in joined:
            missing.append(req)

    return (len(missing) == 0), missing

def call_openai_json(system_prompt: str, user_prompt: str) -> Dict[str, Any]:
    resp = client.responses.create(
        model=os.environ.get("OPENAI_MODEL", "gpt-4.1-mini"),
        input=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=float(os.environ.get("OPENAI_TEMPERATURE", "0.35")),
    )
    raw = resp.output_text
    try:
        return json.loads(raw)
    except Exception as e:
        raise RuntimeError(f"Model output bukan JSON valid: {e}\nRAW:\n{raw}")

def generate_content_with_repair(doc_type: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    if doc_type not in DOC_TYPES:
        raise ValueError(f"doc_type tidak dikenal: {doc_type}")
    cfg = DOC_TYPES[doc_type]

    content = call_openai_json(SYSTEM_PROMPT, build_user_prompt(doc_type, payload, cfg))

    ok, missing = validate_required_sections(cfg, content)
    if ok:
        return content

    repaired = call_openai_json(SYSTEM_PROMPT, build_repair_prompt(doc_type, cfg, payload, content, missing))
    return repaired

# ---------------- DOCX helpers ----------------
def set_default_font(doc: Document, name: str = "Times New Roman", size_pt: int = 12):
    style = doc.styles["Normal"]
    font = style.font
    font.name = name
    font.size = Pt(size_pt)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), name)

def add_center_title(doc: Document, text: str, size_pt: int = 14):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size_pt)

def add_center_bold(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True

def add_justify(doc: Document, text: str, bold: bool = False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    r.bold = bold
    return p

def add_list_number(doc: Document, items: List[str]):
    for it in items:
        p = doc.add_paragraph(str(it), style="List Number")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ---- Native numbering helpers (Word XML) ----
def _next_num_id(numbering) -> int:
    nums = numbering.findall(qn("w:num"))
    return 1 if not nums else max(int(n.get(qn("w:numId"))) for n in nums) + 1

def _next_abstract_num_id(numbering) -> int:
    abs_nums = numbering.findall(qn("w:abstractNum"))
    return 0 if not abs_nums else max(int(n.get(qn("w:abstractNumId"))) for n in abs_nums) + 1

def ensure_numbering_ayat_multilevel(doc: Document) -> int:
    """
    Multi-level numbering:
    - Level 0: (1)
    - Level 1: (a)
    - Level 2: 1)
    Returns numId.
    """
    numbering = doc.part.numbering_part.element

    abstract_id = _next_abstract_num_id(numbering)
    num_id = _next_num_id(numbering)

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))

    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), "multilevel")
    abstract.append(mlt)

    def add_level(ilvl: int, fmt: str, text: str, left: int, hanging: int):
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(ilvl))

        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        lvl.append(start)

        numFmt = OxmlElement("w:numFmt")
        numFmt.set(qn("w:val"), fmt)  # decimal / lowerLetter
        lvl.append(numFmt)

        lvlText = OxmlElement("w:lvlText")
        lvlText.set(qn("w:val"), text)  # "(%1)" / "(%2)" / "%3)"
        lvl.append(lvlText)

        lvlJc = OxmlElement("w:lvlJc")
        lvlJc.set(qn("w:val"), "left")
        lvl.append(lvlJc)

        pPr = OxmlElement("w:pPr")
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(left))
        ind.set(qn("w:hanging"), str(hanging))
        pPr.append(ind)
        lvl.append(pPr)

        abstract.append(lvl)

    # Indent guideline (twips): 720=0.5", 1080=0.75", 1440=1"
    add_level(0, "decimal", "(%1)", left=720,  hanging=360)
    add_level(1, "lowerLetter", "(%2)", left=1080, hanging=360)
    add_level(2, "decimal", "%3)",  left=1440, hanging=360)

    numbering.append(abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abs_ref = OxmlElement("w:abstractNumId")
    abs_ref.set(qn("w:val"), str(abstract_id))
    num.append(abs_ref)
    numbering.append(num)

    return num_id

def add_numbered_paragraph(doc: Document, text: str, num_id: int, level: int = 0, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    p.add_run(text)

    pPr = p._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), str(level))
    numId = OxmlElement("w:numId")
    numId.set(qn("w:val"), str(num_id))
    numPr.append(ilvl)
    numPr.append(numId)
    pPr.append(numPr)
    return p

def _coerce_backward_compat(article: Dict[str, Any]) -> Dict[str, Any]:
    """
    Backward compat:
    - If "subarticles" (list[str]) exists and "clauses" is missing, map it to clauses level-0.
    - Accept legacy "subarticles" that were rendered as (1)(2) in v3.
    """
    if article.get("clauses") is None and isinstance(article.get("subarticles"), list):
        article["clauses"] = [{"text": str(t)} for t in article["subarticles"]]
    return article

def _as_list(value: Any) -> List[Any]:
    if value is None:
        return []
    if isinstance(value, list):
        return value
    return [value]

def _as_dict(value: Any) -> Dict[str, Any]:
    return value if isinstance(value, dict) else {}

def _strip_manual_number_prefix(text: str, level: int) -> str:
    """
    Remove manual numbering prefix when native Word numbering is used.
    Level 0 expects (1), (2), ...
    Level 1 expects (a), (b), ...
    Level 2 expects 1), 2), ...
    """
    raw = (text or "").strip()
    if not raw:
        return raw

    if level == 0:
        return re.sub(r"^\(\d+\)\s*", "", raw)
    if level == 1:
        return re.sub(r"^\([a-zA-Z]\)\s*", "", raw)
    if level == 2:
        return re.sub(r"^\d+\)\s*", "", raw)
    return raw

def render_docx(doc_type: str, payload: Dict[str, Any], content: Dict[str, Any], out_path: str):
    meta = _as_dict(payload.get("meta", {}))
    parties = _as_dict(payload.get("parties", {}))
    p1 = _as_dict(parties.get("pihak1", {}) or {})
    p2 = _as_dict(parties.get("pihak2", {}) or {})

    doc = Document()
    set_default_font(doc)

    # Prepare multi-level numbering id for ayat->huruf->angka
    num_id_ayat = ensure_numbering_ayat_multilevel(doc)

    title = meta.get("title") or DOC_TYPES[doc_type]["label"].upper()
    number = meta.get("number")

    add_center_title(doc, title, 14)
    if number:
        add_center_bold(doc, f"Nomor: {number}")
    doc.add_paragraph("")

    if content.get("opening"):
        add_justify(doc, content["opening"])

    # Parties
    if p1 or p2:
        doc.add_paragraph("")
        if p1:
            add_justify(doc, "PIHAK PERTAMA", bold=True)
            add_justify(
                doc,
                f"{p1.get('name','[Nama]')}, beralamat di {p1.get('address','[Alamat]')}, "
                f"diwakili oleh {p1.get('representative','[Nama]')} selaku {p1.get('position','[Jabatan]')}, "
                f"selanjutnya disebut “PIHAK PERTAMA”."
            )
        doc.add_paragraph("")
        if p2:
            add_justify(doc, "PIHAK KEDUA", bold=True)
            add_justify(
                doc,
                f"{p2.get('name','[Nama]')}, beralamat di {p2.get('address','[Alamat]')}, "
                f"diwakili oleh {p2.get('representative','[Nama]')} selaku {p2.get('position','[Jabatan]')}, "
                f"selanjutnya disebut “PIHAK KEDUA”."
            )

    # Definitions
    defs = _as_list(content.get("definitions"))
    if defs:
        doc.add_paragraph("")
        add_center_bold(doc, "DEFINISI")
        for d in defs:
            if isinstance(d, dict):
                add_justify(doc, f"{d.get('term','')}: {d.get('meaning','')}")
            else:
                add_justify(doc, str(d))

    # Binding note
    if content.get("binding_note"):
        doc.add_paragraph("")
        add_justify(doc, content["binding_note"])

    # Articles
    for a_raw in _as_list(content.get("articles")):
        if isinstance(a_raw, dict):
            a = _coerce_backward_compat(dict(a_raw))
        else:
            add_justify(doc, str(a_raw))
            continue

        doc.add_paragraph("")
        add_center_bold(doc, f"PASAL {a.get('no','')}")
        add_center_bold(doc, str(a.get('title','')).upper())

        for para in _as_list(a.get("body")):
            add_justify(doc, str(para))

        # Native multilevel clauses
        for clause in _as_list(a.get("clauses")):
            clause_obj = clause if isinstance(clause, dict) else {"text": str(clause)}
            c_text = _strip_manual_number_prefix(str(clause_obj.get("text", "")), level=0)
            if c_text:
                add_numbered_paragraph(doc, c_text, num_id=num_id_ayat, level=0)

            for item in _as_list(clause_obj.get("items")):
                item_obj = item if isinstance(item, dict) else {"text": str(item)}
                i_text = _strip_manual_number_prefix(str(item_obj.get("text", "")), level=1)
                if i_text:
                    add_numbered_paragraph(doc, i_text, num_id=num_id_ayat, level=1)

                for sub in _as_list(item_obj.get("items")):
                    sub_obj = sub if isinstance(sub, dict) else {"text": str(sub)}
                    s_text = _strip_manual_number_prefix(str(sub_obj.get("text", "")), level=2)
                    if s_text:
                        add_numbered_paragraph(doc, s_text, num_id=num_id_ayat, level=2)

        # Optional standard list
        if a.get("items"):
            add_list_number(doc, [str(x) for x in _as_list(a.get("items"))])

    # Closing
    doc.add_paragraph("")
    if content.get("closing"):
        add_justify(doc, content["closing"])

    # Signatures
    doc.add_paragraph("")
    table = doc.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "PIHAK PERTAMA"
    table.cell(0, 1).text = "PIHAK KEDUA"
    table.cell(1, 0).text = "\n\n\n(____________________)"
    table.cell(1, 1).text = "\n\n\n(____________________)"
    table.cell(2, 0).text = f"Nama: {p1.get('representative','[Nama]')}"
    table.cell(2, 1).text = f"Nama: {p2.get('representative','[Nama]')}"

    doc.save(out_path)

# ---------------- FastAPI ----------------
app = FastAPI(
    title="Contract Document Generator API",
    version="1.4.0",
    description=(
        "API untuk membuat draft dokumen legal berbahasa Indonesia menggunakan OpenAI. "
        "Mendukung output JSON terstruktur dan file DOCX."
    ),
    openapi_tags=[
        {"name": "Utility", "description": "Endpoint utilitas untuk melihat tipe dokumen yang didukung."},
        {"name": "Generation", "description": "Endpoint generasi dokumen legal dalam format JSON atau DOCX."},
    ],
)

OUT_DIR = pathlib.Path(os.environ.get("OUT_DIR", "./out"))
OUT_DIR.mkdir(parents=True, exist_ok=True)

class Party(BaseModel):
    name: str = Field(..., description="Nama badan/perusahaan atau individu")
    address: str = Field(..., description="Alamat resmi pihak")
    representative: str = Field(..., description="Nama penandatangan/pihak yang mewakili")
    position: str = Field(..., description="Jabatan penandatangan")

class Meta(BaseModel):
    title: Optional[str] = Field(default=None, description="Judul dokumen. Jika kosong akan pakai default dari doc_type")
    number: Optional[str] = Field(default=None, description="Nomor dokumen")
    date: Optional[str] = Field(default=None, description="Tanggal dokumen, contoh: 2026-02-26")
    city: Optional[str] = Field(default=None, description="Kota penandatanganan")
    language: str = Field(default="id", description="Bahasa dokumen")

class BusinessContext(BaseModel):
    scope: Optional[str] = Field(default=None, description="Ruang lingkup kerja sama")
    revenue_share: Optional[str] = Field(default=None, description="Skema pembagian hasil")
    term: Optional[str] = Field(default=None, description="Masa berlaku perjanjian")
    confidentiality: Optional[bool] = Field(default=True, description="Aktifkan klausul kerahasiaan")
    dispute: Optional[str] = Field(default=None, description="Mekanisme penyelesaian sengketa")
    exclusivity: Optional[bool] = Field(default=None, description="Apakah kerja sama bersifat eksklusif")
    notes: Optional[str] = Field(default=None, description="Catatan tambahan untuk konteks bisnis")

    model_config = {
        "extra": "allow"
    }

class DocRequest(BaseModel):
    meta: Meta = Field(default_factory=Meta)
    parties: Dict[str, Party] = Field(default_factory=dict, description="Map pihak, gunakan key: pihak1 dan pihak2")
    business_context: BusinessContext = Field(
        default_factory=BusinessContext,
        description="Konteks bisnis. Boleh tambah atribut bebas sesuai kebutuhan."
    )
    side_letter: Optional[Dict[str, Any]] = Field(default=None, description="Data tambahan untuk side letter/addendum")
    extra: Optional[Dict[str, Any]] = Field(default=None, description="Data bebas tambahan, misalnya deliverables atau timeline")

    model_config = {
        "json_schema_extra": {
            "example": {
                "meta": {
                    "title": "PERJANJIAN KERJA SAMA",
                    "number": "001/PKS/II/2026",
                    "date": "2026-02-26",
                    "city": "Jakarta",
                    "language": "id",
                },
                "parties": {
                    "pihak1": {
                        "name": "PT Alpha Indonesia",
                        "address": "Jl. Sudirman No. 1, Jakarta",
                        "representative": "Andi Pratama",
                        "position": "Direktur Utama",
                    },
                    "pihak2": {
                        "name": "PT Beta Solusi Digital",
                        "address": "Jl. Gatot Subroto No. 10, Jakarta",
                        "representative": "Sinta Maharani",
                        "position": "Direktur",
                    },
                },
                "business_context": {
                    "scope": "Pengembangan dan operasional sistem CRM",
                    "revenue_share": "60:40",
                    "term": "24 bulan",
                    "confidentiality": True,
                    "dispute": "BANI Jakarta",
                    "exclusivity": False,
                    "notes": "Termasuk masa transisi 30 hari setelah berakhirnya perjanjian.",
                    "sla": "Respon insiden kritikal maksimal 2 jam",
                    "go_live_target": "Q3 2026",
                },
                "extra": {
                    "deliverables": ["Analisis kebutuhan", "Implementasi", "Maintenance"],
                    "payment_terms": "Termin bulanan",
                },
            }
        }
    }

@app.get(
    "/doc-types",
    tags=["Utility"],
    summary="List tipe dokumen",
    description="Mengembalikan daftar `doc_type` yang didukung beserta metadata konfigurasinya.",
    responses={
        200: {
            "description": "Daftar tipe dokumen berhasil diambil",
            "content": {
                "application/json": {
                    "example": {
                        "doc_types": {
                            "pks": {"label": "Perjanjian Kerja Sama"},
                            "mou": {"label": "Memorandum of Understanding"},
                        }
                    }
                }
            },
        }
    },
)
def list_doc_types():
    return {"doc_types": DOC_TYPES}

@app.post(
    "/docs/{doc_type}/json",
    tags=["Generation"],
    summary="Generate dokumen legal dalam format JSON",
    description=(
        "Membuat draft dokumen berdasarkan `doc_type` dan payload. "
        "Jika bagian wajib belum lengkap, API akan melakukan satu kali auto-repair."
    ),
    responses={
        200: {
            "description": "Draft JSON berhasil dibuat",
            "content": {
                "application/json": {
                    "example": {
                        "ok": True,
                        "missing": [],
                        "content": {
                            "opening": "Pada hari ini ...",
                            "definitions": [],
                            "articles": [{"no": 1, "title": "Ruang Lingkup", "body": ["..."]}],
                            "closing": "Demikian perjanjian ini ...",
                        },
                    }
                }
            },
        },
        404: {
            "description": "doc_type tidak dikenali"
        },
        500: {
            "description": "Konfigurasi API key atau proses generasi gagal"
        },
    },
)
def generate_doc_json(
    doc_type: str = Path(..., description="Tipe dokumen, contoh: pks, mou, nda, addendum") ,
    req: DocRequest = ...,
):
    if not os.environ.get("OPENAI_API_KEY"):
        raise HTTPException(status_code=500, detail="OPENAI_API_KEY belum diset")

    if doc_type not in DOC_TYPES:
        raise HTTPException(status_code=404, detail={"error": "doc_type tidak dikenal", "choices": list(DOC_TYPES.keys())})

    payload = req.model_dump()

    try:
        content = generate_content_with_repair(doc_type, payload)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    ok, missing = validate_required_sections(DOC_TYPES[doc_type], content)
    return JSONResponse({"ok": ok, "missing": missing, "content": content})

@app.post(
    "/docs/{doc_type}/docx",
    tags=["Generation"],
    summary="Generate dokumen legal dalam format DOCX",
    description=(
        "Membuat draft dokumen. "
        "Default mengembalikan file `.docx` sebagai attachment (`response_type=file`). "
        "Jika `response_type=buffer`, response berupa JSON dengan field `buffer_base64`."
    ),
    responses={
        200: {
            "description": "Response DOCX berhasil dibuat (file attachment atau JSON buffer)",
            "content": {
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document": {
                    "schema": {"type": "string", "format": "binary"}
                },
                "application/json": {
                    "example": {
                        "ok": True,
                        "filename": "contract_pks.docx",
                        "mime_type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        "size_bytes": 48231,
                        "buffer_base64": "UEsDBBQABgAIAAAAIQ..."
                    }
                }
            },
        },
        404: {
            "description": "doc_type tidak dikenali"
        },
        500: {
            "description": "Konfigurasi API key atau proses render DOCX gagal"
        },
    },
)
def generate_doc_docx(
    doc_type: str = Path(..., description="Tipe dokumen, contoh: pks, mou, nda, addendum") ,
    req: DocRequest = ...,
    response_type: str = Query(
        default="file",
        description="Tipe response: `file` (attachment DOCX) atau `buffer` (JSON base64).",
        pattern="^(file|buffer)$",
    ),
):
    if not os.environ.get("OPENAI_API_KEY"):
        raise HTTPException(status_code=500, detail="OPENAI_API_KEY belum diset")

    if doc_type not in DOC_TYPES:
        raise HTTPException(status_code=404, detail={"error": "doc_type tidak dikenal", "choices": list(DOC_TYPES.keys())})

    payload = req.model_dump()

    try:
        content = generate_content_with_repair(doc_type, payload)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    file_id = uuid.uuid4().hex
    out_path = OUT_DIR / f"{doc_type}_{file_id}.docx"

    try:
        render_docx(doc_type, payload, content, str(out_path))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Gagal render DOCX: {e}")

    if response_type == "buffer":
        try:
            raw_bytes = out_path.read_bytes()
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Gagal membaca file DOCX: {e}")

        return JSONResponse(
            {
                "ok": True,
                "filename": f"{doc_type}.docx",
                "mime_type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "size_bytes": len(raw_bytes),
                "buffer_base64": base64.b64encode(raw_bytes).decode("ascii"),
            }
        )

    return FileResponse(
        path=str(out_path),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=f"{doc_type}.docx",
    )
