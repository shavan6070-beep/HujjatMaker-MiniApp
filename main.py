import os, json, hmac, hashlib, urllib.parse, io, zipfile
from datetime import datetime
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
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

def make_docx(data, photo_bytes):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5); sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2); sec.right_margin = Cm(1.5)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"; normal.font.size = Pt(11)

    if photo_bytes:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run().add_picture(io.BytesIO(photo_bytes), width=Cm(3), height=Cm(4))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("МАЪЛУМОТНОМА"); r.bold = True; r.font.name = "Times New Roman"; r.font.size = Pt(16)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(data.get("fio", "")); r.bold = True; r.font.size = Pt(13)

    works = data.get("work", [])
    if works:
        p = doc.add_paragraph()
        r = p.add_run("МЕҲНАТ ФАОЛИЯТИ"); r.bold = True
        for item in works:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            p.add_run(f'{item.get("period","")}: ').bold = True
            p.add_run(item.get("position",""))

    fields = [
        ("Туғилган йили:", "birth_year"), ("Миллати:", "nationality"),
        ("Маълумоти:", "education"), ("Маълумоти бўйича мутахассислиги:", "specialty"),
        ("Илмий даражаси:", "degree"), ("Қайси чет тилларини билади:", "languages"),
        ("Давлат мукофотлари билан тақдирланганми (қанақа):", "awards"),
        ("Халқ депутатлари, республика, вилоят, шаҳар ва туман Кенгаши депутатими ёки бошқа сайланадиган органларнинг аъзосими (тўлиқ кўрсатилиши лозим):", "elected"),
        ("Туғилган жойи:", "birth_place"), ("Партиявийлиги:", "party"),
        ("Тамомлаган:", "graduated"), ("Илмий унвони:", "academic_title"),
        ("Ҳарбий (махсус) унвони:", "military_rank"),
    ]
    for label, key in fields:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.add_run(label + " ").bold = True
        p.add_run(data.get(key, "") or "—")

    relatives = data.get("relatives", [])
    if relatives:
        doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("ФИОнинг ЯҚИН ҚАРИНДОШЛАРИ ҲАҚИДА МАЪЛУМОТ")
        r.bold = True; r.font.size = Pt(13)
        table = doc.add_table(rows=1, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        headers = ["Қариндошлиги", "Фамилияси, исми ва отасининг исми", "Туғилган йили ва жойи", "Иш жойи ва лавозими", "Турар жойи"]
        for i, h in enumerate(headers):
            set_cell_text(table.rows[0].cells[i], h, True, 8); set_cell_shading(table.rows[0].cells[i], "D9EAD3")
        for rel in relatives:
            cells = table.add_row().cells
            vals = [rel.get("relation",""), rel.get("name",""), rel.get("birth",""), rel.get("job",""), rel.get("address","")]
            for i, v in enumerate(vals):
                set_cell_text(cells[i], v, False, 8)
                cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def make_pdf(data, photo_bytes):
    out = io.BytesIO()
    pdf = SimpleDocTemplate(out, pagesize=A4, rightMargin=1.5*cm, leftMargin=2*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    if Path(font_path).exists():
        pdfmetrics.registerFont(TTFont("DV", font_path))
        pdfmetrics.registerFont(TTFont("DVB", bold_path if Path(bold_path).exists() else font_path))
        font, bold = "DV", "DVB"
    else:
        font, bold = "Helvetica", "Helvetica-Bold"
    styles = getSampleStyleSheet()
    body = ParagraphStyle("UzBody", parent=styles["BodyText"], fontName=font, fontSize=8.5, leading=12, spaceAfter=4)
    heading = ParagraphStyle("UzHeading", parent=body, fontName=bold, fontSize=14, alignment=1, spaceAfter=8)
    name_style = ParagraphStyle("UzName", parent=body, fontName=bold, fontSize=11, alignment=1, spaceAfter=10)
    story = []
    if photo_bytes:
        try:
            im = RLImage(io.BytesIO(photo_bytes), width=3*cm, height=4*cm)
            im.hAlign = "RIGHT"; story.append(im)
        except Exception:
            pass
    story += [Paragraph("МАЪЛУМОТНОМА", heading), Paragraph(data.get("fio",""), name_style)]
    for w in data.get("work", []):
        story.append(Paragraph(f'<b>{w.get("period","")}</b>: {w.get("position","")}', body))
    story.append(Spacer(1, 6))
    fields = [
        ("Туғилган йили:", "birth_year"), ("Миллати:", "nationality"),
        ("Маълумоти:", "education"), ("Маълумоти бўйича мутахассислиги:", "specialty"),
        ("Илмий даражаси:", "degree"), ("Қайси чет тилларини билади:", "languages"),
        ("Давлат мукофотлари билан тақдирланганми (қанақа):", "awards"),
        ("Халқ депутатлари, республика, вилоят, шаҳар ва туман Кенгаши депутатими ёки бошқа сайланадиган органларнинг аъзосими (тўлиқ кўрсатилиши лозим):", "elected"),
        ("Туғилган жойи:", "birth_place"), ("Партиявийлиги:", "party"),
        ("Тамомлаган:", "graduated"), ("Илмий унвони:", "academic_title"),
        ("Ҳарбий (махсус) унвони:", "military_rank"),
    ]
    for label, key in fields:
        value = (data.get(key, "") or "—").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        story.append(Paragraph(f"<b>{label}</b> {value}", body))
    rels = data.get("relatives", [])
    if rels:
        from reportlab.platypus import PageBreak
        story.append(PageBreak())
        story.append(Paragraph("ФИОнинг ЯҚИН ҚАРИНДОШЛАРИ ҲАҚИДА МАЪЛУМОТ", heading))
        rows = [[Paragraph(f"<b>{x}</b>", body) for x in ["Қариндошлиги", "Фамилияси, исми ва отасининг исми", "Туғилган йили ва жойи", "Иш жойи ва лавозими", "Турар жойи"]]]
        for r in rels:
            rows.append([Paragraph((r.get(k,"") or "—").replace("&","&amp;").replace("<","&lt;"), body) for k in ["relation","name","birth","job","address"]])
        t = Table(rows, colWidths=[2.2*cm, 3.3*cm, 3.0*cm, 3.3*cm, 3.2*cm], repeatRows=1)
        t.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.4,colors.grey),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#D9EAD3")),("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]))
        story.append(t)
    pdf.build(story)
    return out.getvalue()

@app.post("/api/generate")
async def generate(payload: str = Form(...), photo: UploadFile | None = File(None), init_data: str = Form("")):
    if REQUIRE_TELEGRAM_AUTH:
        verify_init_data(init_data)
    try:
        data = json.loads(payload)
    except Exception:
        raise HTTPException(400, "Ma'lumotlar formati noto'g'ri.")
    if not data.get("fio", "").strip():
        raise HTTPException(400, "F.I.O. kiritilishi shart.")
    photo_bytes = await photo.read() if photo else None
    docx_bytes = make_docx(data, photo_bytes)
    pdf_bytes = make_pdf(data, photo_bytes)
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, "w", zipfile.ZIP_DEFLATED) as z:
        safe = "".join(c for c in data["fio"] if c.isalnum() or c in " _-").strip().replace(" ", "_") or "malumotnoma"
        z.writestr(f"{safe}.docx", docx_bytes)
        z.writestr(f"{safe}.pdf", pdf_bytes)
    mem.seek(0)
    return StreamingResponse(mem, media_type="application/zip", headers={"Content-Disposition": 'attachment; filename="HujjatMaker_hujjatlar.zip"'})

@app.get("/health")
def health():
    return {"status": "ok"}
