# 📊 Slayd Bot — AI orqali PowerPoint prezentatsiya generatori

Telegram bot: foydalanuvchi mavzu yozadi → sun'iy intellekt (Groq / Llama) mazmunli, faktlarga
asoslangan kontent tuzadi → bot professional dizaynli **.pptx** faylini avtomatik yaratib beradi.

## ✨ Imkoniyatlar

- **AI-kontent generatsiyasi** — Groq API (Llama 3.3 70B) orqali mavzuga oid, aniq fakt va
  misollarga boy slayd matnlari yaratiladi (shunchaki mavzu nomlarini takrorlamaydi).
- **7 xil slayd dizayni** — vertikal ro'yxat, ikki ustun, highlight-karta, kartalar grid,
  timeline, taqqoslash (VS) va katta-iqtibos paneli. Layout har bir slayddagi bullet soniga
  qarab avtomatik tanlanadi.
- **8 ta rang palitrasi** — Midnight, Forest, Ocean, Teal, Cherry, Sunset, Royal, Slate.
- **Telegram inline tugmalar** orqali qulay boshqaruv (slaydlar soni, rang tanlash).
- Har bir slayd uchun spiker izohlari (**speaker notes**) ham qo'shiladi.
- Xatolarga chidamli: AI bo'sh yoki sifatsiz javob qaytarsa, avtomatik qayta urinadi.

## 🖼️ Qanday ishlaydi

1. `/start` → mavzuni yozasiz (masalan: *«O'zbekistonda IT sohasining rivojlanishi»*)
2. Slaydlar sonini tanlaysiz (5 / 8 / 12 ta)
3. Rang sxemasini tanlaysiz
4. Bir necha soniyada tayyor `.pptx` fayl Telegram orqali yuboriladi

## 🗂️ Loyiha tuzilishi

```
.
├── bot.py              # Asosiy bot kodi (Telegram + Groq + pptx generatsiya)
├── requirements.txt    # Python bog'liqliklari
├── .env.example        # Muhit o'zgaruvchilari namunasi
├── .gitignore
└── README.md
```

## ⚙️ O'rnatish

### 1. Repozitoriyni klonlash

```bash
git clone https://github.com/<username>/<repo-nomi>.git
cd <repo-nomi>
```

### 2. Virtual muhit yaratish (tavsiya etiladi)

```bash
python3 -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
```

### 3. Bog'liqliklarni o'rnatish

```bash
pip install -r requirements.txt
```

### 4. Muhit o'zgaruvchilarini sozlash

`.env.example` faylidan nusxa oling va o'z ma'lumotlaringizni kiriting:

```bash
cp .env.example .env
```

`.env` faylini ochib to'ldiring:

```env
TELEGRAM_BOT_TOKEN=your_telegram_bot_token
GROQ_API_KEY=your_groq_api_key
GROQ_MODEL=llama-3.3-70b-versatile
```

- **Telegram tokenini** olish: [@BotFather](https://t.me/BotFather) ga `/newbot` yuboring.
- **Groq API kalitini** olish: [console.groq.com/keys](https://console.groq.com/keys)

### 5. Botni ishga tushirish

```bash
python bot.py
```

## 🧩 Ishlatilgan texnologiyalar

| Kutubxona | Vazifasi |
|---|---|
| [aiogram 3](https://docs.aiogram.dev/) | Telegram Bot API bilan ishlash |
| [groq](https://pypi.org/project/groq/) | Llama modeli orqali kontent generatsiyasi |
| [python-pptx](https://python-pptx.readthedocs.io/) | `.pptx` fayllarini dasturiy yaratish |
| [python-dotenv](https://pypi.org/project/python-dotenv/) | `.env` fayldan sozlamalarni o'qish |

## 🛠️ Sozlash va moslashtirish

- **Rang palitralari** — `bot.py` ichidagi `PALETTES` lug'atiga yangi rang sxemasi qo'shishingiz mumkin.
- **Slayd dizaynlari** — yangi layout qo'shish uchun `_layout_*` funksiyalaridan namuna olib,
  `_pick_layout()` funksiyasidagi mos ro'yxatga qo'shing.
- **AI prompt** — `SYSTEM_PROMPT` o'zgaruvchisini tahrirlab, kontent uslubini o'zgartirishingiz mumkin
  (masalan boshqa tilda, boshqa ohangda yoki boshqa formatda javob olish uchun).

## ❗ Muhim eslatmalar

- AI (Llama) tomonidan keltirilgan faktlar va raqamlar **avtomatik tekshirilmaydi** — rasmiy yoki
  mijozga taqdim etiladigan prezentatsiyalar uchun natijani qo'lda tekshirib chiqish tavsiya etiladi.
- `.env` faylini hech qachon repozitoriyga qo'shmang — u `.gitignore` orqali allaqachon chetlab
  o'tilgan.
- Bot bir vaqtning o'zida ko'p foydalanuvchi so'roviga xizmat qilishi mumkin, ammo Groq API
  so'rov chegaralariga (rate limit) e'tibor bering.

## 📄 Litsenziya

Ushbu loyihani o'zingiz xohlagan litsenziya ostida tarqatishingiz mumkin (masalan MIT) —
GitHub'da repo yaratganda mos `LICENSE` faylini qo'shing.
