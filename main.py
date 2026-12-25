import os, json, hmac, hashlib, urllib.parse, io, sqlite3, uuid
from contextlib import contextmanager
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import httpx
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Header
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import cm

BASE = Path(__file__).parent
app = FastAPI(title="HujjatMaker Mini App")
app.mount("/static", StaticFiles(directory=str(BASE / "static")), name="static")

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
REQUIRE_TELEGRAM_AUTH = os.getenv("REQUIRE_TELEGRAM_AUTH", "true").lower() == "true"
DATA_DIR = Path(os.getenv("DATA_DIR", str(BASE / "data")))
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "hujjatmaker.sqlite3"


@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db():
    with db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS documents (
                id TEXT PRIMARY KEY,
                user_id TEXT NOT NULL,
                fio TEXT NOT NULL,
                language TEXT NOT NULL,
                payload_json TEXT NOT NULL,
                photo BLOB,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_documents_user ON documents(user_id, updated_at DESC)")


init_db()


def verify_init_data(init_data: str):
    if not BOT_TOKEN:
        raise HTTPException(500, "Serverda BOT_TOKEN sozlanmagan.")
    if not init_data:
        raise HTTPException(401, "Telegram orqali oching.")
    data = dict(urllib.parse.parse_qsl(init_data, keep_blank_values=True))
    received_hash = data.pop("hash", None)
    if not received_hash:
        raise HTTPException(401, "Telegram ma'lumotlari tasdiqlanmadi.")
    check_string = "\n".join(f"{k}={v}" for k, v in sorted(data.items()))
    secret_key = hmac.new(b"WebAppData", BOT_TOKEN.encode(), hashlib.sha256).digest()
    calculated = hmac.new(secret_key, check_string.encode(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(calculated, received_hash):
        raise HTTPException(401, "Telegram sessiyasi haqiqiy emas.")
    try:
        auth_date = int(data.get("auth_date", "0"))
        if abs(int(datetime.now(timezone.utc).timestamp()) - auth_date) > 86400:
            raise HTTPException(401, "Telegram sessiyasi eskirgan. Ilovani qayta oching.")
    except ValueError:
        raise HTTPException(401, "Telegram sessiyasi noto'g'ri.")
    try:
        user = json.loads(data.get("user", "{}"))
        if not user.get("id"):
            raise ValueError("user id missing")
        return user
    except Exception:
        raise HTTPException(401, "Telegram foydalanuvchisi aniqlanmadi.")


def current_user(init_data: str):
    if REQUIRE_TELEGRAM_AUTH:
        return verify_init_data(init_data)
    # Development-only mode. Do not disable Telegram auth on a public production bot.
    return {"id": 0, "first_name": "Local test"}


def safe_filename(value: str):
    cleaned = "".join(c for c in str(value or "") if c.isalnum() or c in " _-").strip()
    return cleaned.replace(" ", "_")[:80] or "malumotnoma"


@app.get("/", response_class=HTMLResponse)
def home():
    return (BASE / "static" / "index.html").read_text(encoding="utf-8")


@app.get("/health")
def health():
    return {"status": "ok"}


def set_cell_shading(cell, fill="EAF2F8"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False, size=9):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(str(text or "—"))
    r.bold = bold
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)


LABELS = {
    "uz": {"title":"MA’LUMOTNOMA", "work":"MEHNAT FAOLIYATI", "relatives":"YAQIN QARINDOSHLARI HAQIDA MA’LUMOT", "fields":[("Familiyasi, ismi va otasining ismi:","fio"),("Tug‘ilgan sana:","birth_date"),("Tug‘ilgan joyi:","birth_place"),("Millati:","nationality"),("Ma’lumoti:","education"),("Tamomlagan:","graduated"),("Ma’lumoti bo‘yicha mutaxassisligi:","specialty"),("Ilmiy darajasi:","degree"),("Ilmiy unvoni:","academic_title"),("Qaysi chet tillarini biladi:","languages"),("Partiyaviyligi:","party"),("Davlat mukofotlari bilan taqdirlanganmi (qaysi):","awards"),("Harbiy (maxsus) unvoni:","military_rank"),("Xalq deputatlari Kengashi deputatimi yoki boshqa saylanadigan organ a’zosimi:","elected")], "table":["Qarindoshligi","Familiyasi, ismi va otasining ismi","Tug‘ilgan yili va joyi","Ish joyi va lavozimi","Turar joyi"]},
    "uzc": {"title":"МАЪЛУМОТНОМА", "work":"МЕҲНАТ ФАОЛИЯТИ", "relatives":"ЯҚИН ҚАРИНДОШЛАРИ ҲАҚИДА МАЪЛУМОТ", "fields":[("Фамилияси, исми ва отасининг исми:","fio"),("Туғилган сана:","birth_date"),("Туғилган жойи:","birth_place"),("Миллати:","nationality"),("Маълумоти:","education"),("Тамомлаган:","graduated"),("Маълумоти бўйича мутахассислиги:","specialty"),("Илмий даражаси:","degree"),("Илмий унвони:","academic_title"),("Қайси чет тилларини билади:","languages"),("Партиявийлиги:","party"),("Давлат мукофотлари билан тақдирланганми (қандай):","awards"),("Ҳарбий (махсус) унвони:","military_rank"),("Халқ депутатлари Кенгаши депутатими ёки бошқа сайланадиган орган аъзосими:","elected")], "table":["Қариндошлиги","Фамилияси, исми ва отасининг исми","Туғилган йили ва жойи","Иш жойи ва лавозими","Турар жойи"]},
    "ru": {"title":"СПРАВКА", "work":"ТРУДОВАЯ ДЕЯТЕЛЬНОСТЬ", "relatives":"СВЕДЕНИЯ О БЛИЗКИХ РОДСТВЕННИКАХ", "fields":[("Фамилия, имя и отчество:","fio"),("Дата рождения:","birth_date"),("Место рождения:","birth_place"),("Национальность:","nationality"),("Образование:","education"),("Окончил(а):","graduated"),("Специальность по образованию:","specialty"),("Учёная степень:","degree"),("Учёное звание:","academic_title"),("Иностранные языки:","languages"),("Партийность:","party"),("Государственные награды (какие):","awards"),("Воинское (специальное) звание:","military_rank"),("Членство в выборных органах:","elected")], "table":["Степень родства","Фамилия, имя и отчество","Год и место рождения","Место работы и должность","Место жительства"]},
    "en": {"title":"REFERENCE", "work":"EMPLOYMENT HISTORY", "relatives":"INFORMATION ABOUT CLOSE RELATIVES", "fields":[("Full name:","fio"),("Date of birth:","birth_date"),("Place of birth:","birth_place"),("Nationality:","nationality"),("Education:","education"),("Graduated from:","graduated"),("Specialty:","specialty"),("Academic degree:","degree"),("Academic title:","academic_title"),("Foreign languages:","languages"),("Party affiliation:","party"),("State awards (which):","awards"),("Military (special) rank:","military_rank"),("Membership in elected bodies:","elected")], "table":["Relationship","Full name","Year and place of birth","Workplace and position","Home address"]}
}


def get_labels(data):
    return LABELS.get(data.get("language", "uzc"), LABELS["uzc"])


def make_docx(data, photo_bytes):
    labels = get_labels(data)
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11)

    header = doc.add_table(rows=1, cols=2)
    header.alignment = WD_TABLE_ALIGNMENT.CENTER
    header.autofit = False
    header.columns[0].width = Cm(13)
    header.columns[1].width = Cm(3)
    left, right = header.rows[0].cells
    left.width = Cm(13)
    right.width = Cm(3)
    p = left.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(labels["title"])
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    p = left.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(str(data.get("fio", "")))
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    if photo_bytes:
        try:
            p = right.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.add_run().add_picture(io.BytesIO(photo_bytes), width=Cm(3), height=Cm(4))
        except Exception:
            pass

    fields = [(label, key) for label, key in labels["fields"] if key != "fio"]
    table = doc.add_table(rows=0, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for label, key in fields:
        cells = table.add_row().cells
        value = data.get(key, "")
        if key == "birth_date" and not value:
            value = data.get("birth_year", "")
        set_cell_text(cells[0], label, True, 9)
        set_cell_text(cells[1], value, False, 10)
        cells[0].width = Cm(7.5)
        cells[1].width = Cm(9)
        cells[0].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        cells[1].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    works = data.get("work", []) or []
    if works:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(labels["work"])
        r.bold = True
        r.font.size = Pt(12)
        work_table = doc.add_table(rows=1, cols=3)
        work_table.style = "Table Grid"
        for cell, text in zip(work_table.rows[0].cells, ["Ish davri", "Ish joyi", "Lavozimi"]):
            set_cell_text(cell, text, True, 9)
            set_cell_shading(cell)
        for item in works:
            cells = work_table.add_row().cells
            for cell, key in zip(cells, ["period", "place", "position"]):
                set_cell_text(cell, item.get(key, ""), False, 9)

    relatives = data.get("relatives", []) or []
    if relatives:
        doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(labels["relatives"])
        r.bold = True
        r.font.size = Pt(12)
        rel_table = doc.add_table(rows=1, cols=5)
        rel_table.style = "Table Grid"
        for cell, text in zip(rel_table.rows[0].cells, labels["table"]):
            set_cell_text(cell, text, True, 8)
            set_cell_shading(cell)
        for rel in relatives:
            values = [
                rel.get("relationship", rel.get("relation", "")),
                rel.get("name", ""),
                rel.get("birth", ""),
                rel.get("job", ""),
                rel.get("address", "")
            ]
            cells = rel_table.add_row().cells
            for cell, value in zip(cells, values):
                set_cell_text(cell, value, False, 8)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def make_pdf(data, photo_bytes):
    from xml.sax.saxutils import escape
    from reportlab.platypus import PageBreak, KeepTogether

    labels = get_labels(data)
    out = io.BytesIO()

    pdf = SimpleDocTemplate(
        out,
        pagesize=A4,
        rightMargin=1.5*cm,
        leftMargin=1.5*cm,
        topMargin=1.3*cm,
        bottomMargin=1.3*cm
    )

    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"

    if Path(font_path).exists():
        if "HMDejaVu" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("HMDejaVu", font_path))
            pdfmetrics.registerFont(
                TTFont("HMDejaVu-Bold", bold_path)
            )
        font, bold = "HMDejaVu", "HMDejaVu-Bold"
    else:
        font, bold = "Helvetica", "Helvetica-Bold"

    styles = getSampleStyleSheet()

    body = ParagraphStyle(
        "HMBody",
        parent=styles["BodyText"],
        fontName=font,
        fontSize=8.5,
        leading=11,
        spaceAfter=2
    )

    heading = ParagraphStyle(
        "HMHeading",
        parent=body,
        fontName=bold,
        fontSize=12,
        leading=15,
        alignment=1,
        spaceAfter=3
    )

    name_style = ParagraphStyle(
        "HMName",
        parent=body,
        fontName=bold,
        fontSize=10,
        alignment=1,
        spaceAfter=5
    )

    label_style = ParagraphStyle(
        "HMLabel",
        parent=body,
        fontName=bold,
        fontSize=8,
        leading=10
    )

    value_style = ParagraphStyle(
        "HMValue",
        parent=body,
        fontSize=9,
        leading=11,
        spaceAfter=5
    )

    story = []

    # SARLAVHA VA FOTO
    title_content = [
        Paragraph(escape(labels["title"]), heading),
        Paragraph(escape(data.get("fio", "")), name_style)
    ]

    photo = ""
    if photo_bytes:
        try:
            photo = RLImage(
                io.BytesIO(photo_bytes),
                width=3*cm,
                height=4*cm
            )
        except Exception:
            photo = ""

    header = Table(
        [[title_content, photo]],
        colWidths=[14*cm, 3.5*cm]
    )

    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("ALIGN", (1, 0), (1, 0), "RIGHT"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5)
    ]))

    story.append(header)

    # SHAXSIY MA'LUMOTLAR: IKKI USTUN
    fields = [
        (label, key)
        for label, key in labels["fields"]
        if key != "fio"
    ]

    rows = []

    for i in range(0, len(fields), 2):
        row = []

        for j in range(2):
            if i + j >= len(fields):
                row.append("")
                continue

            label, key = fields[i + j]
            value = data.get(key, "")

            if key == "birth_date" and not value:
                value = data.get("birth_year", "")

            content = [
                Paragraph(escape(label), label_style),
                Paragraph(escape(str(value or "—")), value_style)
            ]

            row.append(content)

        rows.append(row)

    personal_table = Table(
        rows,
        colWidths=[8.75*cm, 8.75*cm]
    )

    personal_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1)
    ]))

    story.append(personal_table)

    # MEHNAT FAOLIYATI
    works = data.get("work", [])

    if works:
        story.append(Spacer(1, 8))
        story.append(Paragraph(escape(labels["work"]), heading))

        for item in works:
            period = escape(str(item.get("period", "")))
            place = escape(str(item.get("place", "")))
            position = escape(str(item.get("position", "")))

            story.append(
                Paragraph(
                    f"{period} – {place} – {position}",
                    body
                )
            )

    # YAQIN QARINDOSHLAR
    relatives = data.get("relatives", [])

    if relatives:
        story.append(PageBreak())

        story.append(
            Paragraph(
                escape(data.get("fio", "")),
                name_style
            )
        )

        story.append(
            Paragraph(
                escape(labels["relatives"]),
                heading
            )
        )

        rows = [[
            Paragraph(escape(str(x)), label_style)
            for x in labels["table"]
        ]]

        for rel in relatives:
            values = [
                rel.get("relation", rel.get("relationship", "")),
                rel.get("name", ""),
                rel.get("birth", ""),
                rel.get("job", ""),
                rel.get("address", "")
            ]

            rows.append([
                Paragraph(
                    escape(str(value or "—")),
                    body
                )
                for value in values
            ])

        t = Table(
            rows,
            colWidths=[
                2.2*cm,
                3.4*cm,
                3.1*cm,
                4.0*cm,
                4.3*cm
            ],
            repeatRows=1
        )

        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5)
        ]))

        story.append(t)

    pdf.build(story)
    return out.getvalue()


async def send_document_to_telegram(user_id: str, filename: str, content: bytes, caption: str):
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN sozlanmagan.")
    url = f"https://api.telegram.org/bot{BOT_TOKEN}/sendDocument"
    async with httpx.AsyncClient(timeout=60) as client:
        response = await client.post(
            url,
            data={"chat_id": str(user_id), "caption": caption},
            files={"document": (filename, content, "application/octet-stream")}
        )
    try:
        result = response.json()
    except Exception:
        result = {}
    if not response.is_success or not result.get("ok"):
        description = result.get("description") or f"Telegram HTTP {response.status_code}"
        raise RuntimeError(description)


def normalize_payload(raw):
    language = raw.get("language", "uz")
    personal = raw.get("personal") or {}
    if not str(personal.get("fio", "")).strip():
        raise HTTPException(400, "F.I.O. kiritilishi shart.")
    return {
        "language": language if language in LABELS else "uz",
        "personal": {str(k): str(v or "").strip() for k, v in personal.items()},
        "work": raw.get("work") or [],
        "relatives": raw.get("relatives") or []
    }


@app.get("/api/documents")
async def list_documents(x_telegram_init_data: str = Header(default="", alias="X-Telegram-Init-Data")):
    user = current_user(x_telegram_init_data)
    with db() as conn:
        rows = conn.execute(
            "SELECT id, fio, language, created_at, updated_at FROM documents WHERE user_id=? ORDER BY updated_at DESC",
            (str(user["id"]),)
        ).fetchall()
    return {"documents": [dict(row) for row in rows]}


@app.get("/api/documents/{document_id}")
async def get_document(document_id: str, x_telegram_init_data: str = Header(default="", alias="X-Telegram-Init-Data")):
    user = current_user(x_telegram_init_data)
    with db() as conn:
        row = conn.execute(
            "SELECT id, payload_json, photo FROM documents WHERE id=? AND user_id=?",
            (document_id, str(user["id"]))
        ).fetchone()
    if not row:
        raise HTTPException(404, "Hujjat topilmadi.")
    return {
        "id": row["id"],
        "payload": json.loads(row["payload_json"]),
        "photo_available": row["photo"] is not None
    }


@app.post("/api/generate")
async def generate(
    payload: str = Form(...),
    photo: UploadFile | None = File(None),
    init_data: str = Form(""),
    document_id: str = Form("")
):
    user = current_user(init_data)
    try:
        raw = json.loads(payload)
    except Exception:
        raise HTTPException(400, "Ma'lumotlar formati noto'g'ri.")

    saved_payload = normalize_payload(raw)
    personal = saved_payload["personal"]
    data = dict(personal)
    data.update({
        "language": saved_payload["language"],
        "work": saved_payload["work"],
        "relatives": saved_payload["relatives"]
    })

    photo_bytes = await photo.read() if photo and photo.filename else None
    existing_id = document_id.strip()
    if existing_id and photo_bytes is None:
        with db() as conn:
            old = conn.execute(
                "SELECT photo FROM documents WHERE id=? AND user_id=?",
                (existing_id, str(user["id"]))
            ).fetchone()
        if not old:
            raise HTTPException(404, "Tahrirlanayotgan hujjat topilmadi.")
        photo_bytes = old["photo"]

    try:
        docx_bytes = make_docx(data, photo_bytes)
        pdf_bytes = make_pdf(data, photo_bytes)
    except Exception as exc:
        raise HTTPException(500, f"Hujjat yaratishda xatolik: {str(exc)}")

    now = datetime.now(timezone.utc).isoformat()
    fio = personal["fio"]
    if existing_id:
        with db() as conn:
            cursor = conn.execute(
                """UPDATE documents SET fio=?, language=?, payload_json=?, photo=?, updated_at=?
                   WHERE id=? AND user_id=?""",
                (fio, saved_payload["language"], json.dumps(saved_payload, ensure_ascii=False),
                 photo_bytes, now, existing_id, str(user["id"]))
            )
            if cursor.rowcount == 0:
                raise HTTPException(404, "Tahrirlanayotgan hujjat topilmadi.")
        doc_id = existing_id
    else:
        doc_id = uuid.uuid4().hex
        with db() as conn:
            conn.execute(
                """INSERT INTO documents
                   (id, user_id, fio, language, payload_json, photo, created_at, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (doc_id, str(user["id"]), fio, saved_payload["language"],
                 json.dumps(saved_payload, ensure_ascii=False), photo_bytes, now, now)
            )

    filename_base = safe_filename(fio)
    caption = f"{fio} — HujjatMaker"
    try:
        # Send two independent Telegram documents; no ZIP archive is created.
        await send_document_to_telegram(str(user["id"]), f"{filename_base}.docx", docx_bytes, caption + " (Word)")
        await send_document_to_telegram(str(user["id"]), f"{filename_base}.pdf", pdf_bytes, caption + " (PDF)")
        return JSONResponse({
            "ok": True,
            "document_id": doc_id,
            "telegram_sent": True,
            "message": "Word va PDF fayllari Telegram chatiga alohida yuborildi."
        })
    except Exception as exc:
        return JSONResponse({
            "ok": True,
            "document_id": doc_id,
            "telegram_sent": False,
            "message": "Hujjat saqlandi, lekin Telegramga yuborishda xatolik yuz berdi: " + str(exc)
        })


