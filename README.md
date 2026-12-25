# HujjatMaker Telegram Mini App

Telegram ichida ma’lumotnoma yaratish, avvalgi hujjatlarni ko‘rish va tahrirlash uchun FastAPI Mini App.

## Yangi imkoniyatlar
- Word (`.docx`) va PDF (`.pdf`) Telegram chatiga alohida yuboriladi; ZIP arxiv yaratilmaydi.
- Har bir foydalanuvchining hujjatlari Telegram user ID bo‘yicha alohida saqlanadi.
- `Mening hujjatlarim` bo‘limidan eski ma’lumotnomani ochib tahrirlash mumkin.
- Tahrirlashda yangi rasm tanlanmasa, avvalgi rasm saqlanadi.

## Render sozlamalari
1. GitHub repository'ga loyiha fayllarini yuklang.
2. Render'da New + -> Web Service -> GitHub repository ni tanlang.
3. Build command: `pip install -r requirements.txt`
4. Start command: `uvicorn main:app --host 0.0.0.0 --port $PORT`
5. Environment variables:
   - `BOT_TOKEN` = BotFather bergan bot tokeni (maxfiy saqlang).
   - `REQUIRE_TELEGRAM_AUTH` = `true`
   - `DATA_DIR` = `/var/data`
6. Render'dagi persistent diskni `/var/data` manziliga ulang. **Muhim:** disk ulanmasa, bepul/vaqtinchalik server qayta ishga tushganda SQLite bazasidagi eski hujjatlar yo‘qolishi mumkin. Doimiy saqlash uchun Render persistent disk yoki boshqa doimiy baza kerak.
7. Deploy tugagach, `https://SIZNING-SERVICE.onrender.com/health` sahifasida `{"status":"ok"}` chiqishini tekshiring.

## Telegram'ga ulash
BotFather'da:
- `/mybots` -> `@HujjatMakerUzBot`
- `Bot Settings` -> `Menu Button` (yoki Web App) -> Render bergan HTTPS manzilini kiriting.
- Foydalanuvchi bot chatida `/start` ni bosgan bo‘lishi kerak. Bot shundan keyin Mini App foydalanuvchisiga Word va PDF fayllarini yubora oladi.

## Lokal test
```bash
py -m pip install -r requirements.txt
set BOT_TOKEN=BOTFATHER_TOKEN
set DATA_DIR=./data
py -m uvicorn main:app --host 127.0.0.1 --port 8000
```
Haqiqiy hujjat yaratishni Telegram Mini App ichidan tekshiring. `REQUIRE_TELEGRAM_AUTH=false` faqat lokal ishlab chiqish uchun; ommaviy serverda yoqmang.

## Xavfsizlik
- `BOT_TOKEN` maxfiy. Uni GitHub repository, chat yoki skrinshotga joylamang.
- Backend Telegram `initData` imzosini tekshiradi.
- Foydalanuvchi faqat o‘z Telegram ID'siga bog‘langan hujjatlarni ko‘ra oladi va tahrirlay oladi.
