# HujjatMaker Telegram Mini App

Telegram ichida ma'lumotnoma ma'lumotlarini kiritish va DOCX/PDF tayyorlash uchun boshlang'ich loyiha.

## Render sozlamalari
1. GitHub'ga ushbu papkadagi fayllarni repository sifatida yuklang.
2. Render'da New + -> Web Service -> GitHub repository ni tanlang.
3. `render.yaml` orqali sozlamalar avtomatik olinadi.
4. Environment variable `BOT_TOKEN` ga BotFather tokenini kiriting. Tokenni GitHub'ga yozmang.
5. Deploy tugagach, `https://SIZNING-SERVICE.onrender.com/health` sahifasida `{"status":"ok"}` chiqishini tekshiring.

## Telegram'ga ulash
BotFather'da:
- `/mybots` -> `@HujjatMakerUzBot`
- `Bot Settings` -> `Menu Button` (yoki Web App) -> URL sifatida Render bergan HTTPS manzilini kiriting.
Agar Menu Button menyusi ko'rinmasa, BotFather'dagi `/setmenubutton` ko'rsatmalaridan foydalaning.

## Lokal test
```bash
py -m pip install -r requirements.txt
set BOT_TOKEN=BOTFATHER_TOKEN
py -m uvicorn main:app --host 127.0.0.1 --port 8000
```
Brauzerda oddiy lokal ochish Telegram autentifikatsiyasi yoqilganida hujjat yaratmaydi. Telegram Mini App ichidan ochib tekshiring.

## Xavfsizlik
- BOT_TOKEN maxfiy. Uni GitHub repository, chat yoki skrinshotga joylamang.
- Backend Telegram `initData` imzosini tekshiradi.
- Ilova hozircha ma'lumotlarni bazada saqlamaydi; hujjatni so'rov vaqtida yaratadi va ZIP qaytaradi.
