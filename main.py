import os, json, hmac, hashlib, urllib.parse, io, zipfile
import tempfile
import secrets
import time

from datetime import datetime
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask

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

DOWNLOAD_DIR = Path(tempfile.gettempdir()) / "hujjatmaker_downloads"
DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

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
    # Telegram initData auth_date is checked to prevent stale sessions.
    try:
        auth_date = int(data.get("auth_date", "0"))
        if abs(int(datetime.utcnow().timestamp()) - auth_date) > 86400:
            raise HTTPException(401, "Telegram sessiyasi eskirgan. Ilovani qayta oching.")
    except ValueError:
        raise HTTPException(401, "Telegram sessiyasi noto'g'ri.")

@app.get("/", response_class=HTMLResponse)
def home():
    return (BASE / "static" / "index.html").read_text(encoding="utf-8")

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
    lang = data.get("language", "uzc")
    return LABELS.get(lang, LABELS["uzc"])

def make_docx(data, photo_bytes):
    labels = get_labels(data)
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5); sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2); sec.right_margin = Cm(1.5)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"; normal.font.size = Pt(11)
    if photo_bytes:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run().add_picture(io.BytesIO(photo_bytes), width=Cm(3), height=Cm(4))
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(labels["title"]); r.bold = True; r.font.name = "Times New Roman"; r.font.size = Pt(16)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(data.get("fio", "")); r.bold = True; r.font.size = Pt(13)
    works = data.get("work", [])
    if works:
        p = doc.add_paragraph(); r = p.add_run(labels["work"]); r.bold = True
        for item in works:
            p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(1)
            p.add_run(f'{item.get("period","")}: ').bold = True
            p.add_run(item.get("position", ""))
    for label, key in labels["fields"]:
        if key == "fio":
            continue
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(2)
        p.add_run(label + " ").bold = True
        value = data.get(key, "")
        if key == "birth_date" and not value:
            value = data.get("birth_year", "")
        p.add_run(value or "—")
    relatives = data.get("relatives", [])
    if relatives:
        doc.add_page_break()
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(labels["relatives"]); r.bold = True; r.font.size = Pt(13)
        table = doc.add_table(rows=1, cols=5); table.alignment = WD_TABLE_ALIGNMENT.CENTER; table.style = "Table Grid"
        for i, h in enumerate(labels["table"]):
            set_cell_text(table.rows[0].cells[i], h, True, 8); set_cell_shading(table.rows[0].cells[i], "D9EAD3")
        for rel in relatives:
            cells = table.add_row().cells
            vals = [rel.get("relation",""), rel.get("name",""), rel.get("birth",""), rel.get("job",""), rel.get("address","")]
            for i, v in enumerate(vals):
                set_cell_text(cells[i], v, False, 8); cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    out = io.BytesIO(); doc.save(out); return out.getvalue()

def make_pdf(data, photo_bytes):
    from xml.sax.saxutils import escape
    labels = get_labels(data)
    out = io.BytesIO()
    pdf = SimpleDocTemplate(out, pagesize=A4, rightMargin=1.5*cm, leftMargin=2*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    if Path(font_path).exists():
        if "HMDejaVu" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("HMDejaVu", font_path))
            pdfmetrics.registerFont(TTFont("HMDejaVu-Bold", bold_path if Path(bold_path).exists() else font_path))
        font, bold = "HMDejaVu", "HMDejaVu-Bold"
    else:
        font, bold = "Helvetica", "Helvetica-Bold"
    styles = getSampleStyleSheet()
    body = ParagraphStyle("HMBody", parent=styles["BodyText"], fontName=font, fontSize=8.5, leading=12, spaceAfter=4)
    heading = ParagraphStyle("HMHeading", parent=body, fontName=bold, fontSize=14, alignment=1, spaceAfter=8)
    name_style = ParagraphStyle("HMName", parent=body, fontName=bold, fontSize=11, alignment=1, spaceAfter=10)
    story = []
    if photo_bytes:
        try:
            im = RLImage(io.BytesIO(photo_bytes), width=3*cm, height=4*cm); im.hAlign="RIGHT"; story.append(im)
        except Exception:
            pass
    story += [Paragraph(escape(labels["title"]), heading), Paragraph(escape(data.get("fio", "")), name_style)]
    if data.get("work"):
        story.append(Paragraph(f"<b>{escape(labels['work'])}</b>", body))
    for w in data.get("work", []):
        story.append(Paragraph(f'<b>{escape(str(w.get("period", "")))}</b>: {escape(str(w.get("position", "")))}', body))
    story.append(Spacer(1, 6))
    for label, key in labels["fields"]:
        if key == "fio": continue
        value = data.get(key, "")
        if key == "birth_date" and not value: value = data.get("birth_year", "")
        story.append(Paragraph(f"<b>{escape(label)}</b> {escape(str(value or '—'))}", body))
    rels = data.get("relatives", [])
    if rels:
        from reportlab.platypus import PageBreak
        story.append(PageBreak()); story.append(Paragraph(escape(labels["relatives"]), heading))
        rows = [[Paragraph(f"<b>{escape(x)}</b>", body) for x in labels["table"]]]
        for rel in rels:
            rows.append([Paragraph(escape(str(rel.get(k, "") or "—")), body) for k in ["relation","name","birth","job","address"]])
        t = Table(rows, colWidths=[2.2*cm,3.3*cm,3.0*cm,3.3*cm,3.2*cm], repeatRows=1)
        t.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.4,colors.grey),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#D9EAD3")),("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]))
        story.append(t)
    pdf.build(story); return out.getvalue()




@app.post("/api/generate")
async def generate(
    payload: str = Form(...),
    photo: UploadFile | None = File(None),
    init_data: str = Form("")
):
    if REQUIRE_TELEGRAM_AUTH:
        verify_init_data(init_data)

    try:
        data = json.loads(payload)
    except Exception:
        raise HTTPException(400, "Ma'lumotlar formati noto'g'ri.")

    personal = data.get("personal", {})
    if not str(personal.get("fio", "")).strip():
        raise HTTPException(400, "F.I.O. kiritilishi shart.")

    data.update(personal)
    data["work"] = data.get("work", [])
    data["relatives"] = data.get("relatives", [])

    for rel in data["relatives"]:
        if "relation" not in rel and "relationship" in rel:
            rel["relation"] = rel["relationship"]

    photo_bytes = await photo.read() if photo else None

    try:
        docx_bytes = make_docx(data, photo_bytes)
        pdf_bytes = make_pdf(data, photo_bytes)
    except Exception as e:
        raise HTTPException(500, f"Hujjat yaratishda xatolik: {str(e)}")

    safe = "".join(
        c for c in data["fio"]
        if c.isalnum() or c in " _-"
    ).strip().replace(" ", "_") or "malumotnoma"

    mem = io.BytesIO()
    with zipfile.ZipFile(mem, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{safe}.docx", docx_bytes)
        z.writestr(f"{safe}.pdf", pdf_bytes)

    token = secrets.token_urlsafe(24)
    file_path = DOWNLOAD_DIR / f"{token}.zip"

    
    with open(file_path, "wb") as f:
        f.write(mem.getvalue())

    print("ZIP CREATED:", file_path)
    print("ZIP EXISTS:", file_path.is_file())
    print("ZIP SIZE:", file_path.stat().st_size if file_path.is_file() else 0)


print("ZIP CREATED:", file_path)
print("ZIP EXISTS:", file_path.is_file())
print("ZIP SIZE:", file_path.stat().st_size if file_path.is_file() else 0)

    return JSONResponse({
        "download_url": f"/api/download/{token}",
        "file_name": "HujjatMaker_hujjatlar.zip"
    })


def remove_download_file(path):
    try:
        os.remove(path)
    except OSError:
        pass


@app.get("/api/download/{token}")
async def download_file(token: str):
    if not token or not all(c.isalnum() or c in "_-" for c in token):
        raise HTTPException(404, "Noto'g'ri yuklab olish havolasi.")

    file_path = DOWNLOAD_DIR / f"{token}.zip"

    print("DOWNLOAD REQUEST:", token)
print("DOWNLOAD PATH:", file_path)
print("DOWNLOAD EXISTS:", file_path.is_file())

    if not file_path.is_file():
        raise HTTPException(404, "ZIP fayl topilmadi yoki havola eskirgan.")

    return FileResponse(
        path=str(file_path),
        media_type="application/zip",
        filename="HujjatMaker_hujjatlar.zip",
        background=BackgroundTask(remove_download_file, str(file_path))
    )


@app.get("/health")
def health():
    return {"status": "ok"}


