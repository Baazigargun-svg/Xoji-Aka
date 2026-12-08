# Xoji Aka — mustaqil web va Android tizimi

XA SALES 2026-12-03 manba kodi asosida, Xoji Aka uchun bitta korxonali klon.
Agent, Admin va Ekspeditor Android loyihalari saqlangan. Baza, dastur identifikatorlari,
server manzili va backup yo'llari alohida.

## MUHIM: ishlayotgan Xoji Aka'ni darhol almashtirmang
Eski kod va DB zaxirasini oling. Yangi kodni alohida katalogda tekshiring.
Arxivda jonli SQLite ma'lumotlari va maxfiy kalitlar yo'q. Jonli bazani
GitHub'ga joylamang. Eski DB faqat o'qish rejimida SQLite backup API yordamida
`XOJI_DATA_DIR/tenants/xoji-aka.db` ga ko'chiriladi. Eski fayl saqlanadi.
Ilk ko'chirishda eski va yangi tizimga bir vaqtda yangi buyurtma kiritmang.
Yangi DB mavjud bo'lsa, eski fayl avtomatik qayta ko'chirilmaydi.

## 1. GitHub va PythonAnywhere
1. ZIPni oching; ichidagi Xoji-Aka papkasining **hamma** faylini (yashirin `.github`, `.gitignore`, `.env.example` ham) yangi private repo'ga push qiling.
2. PythonAnywhere Bash konsolda yangi katalogga clone qiling, eski repo papkasiga emas.
3. Mavjud virtualenv'ni buzmasdan yangi virtualenv yarating, so'ng `pip install -r requirements.txt`.
4. `.env.example` dan maxfiy .env yarating. `XOJI_ENV_FILE` ni WSGI faylda belgilang.
   `XOJI_LEGACY_DB` uchun eski DB'ning aniq yo'lini toping, taxmin qilib ishlatmang.
   `ADMIN_LOGIN` va `ADMIN_PASSWORD` (kamida 8 belgi) yangi tenant adminini yaratadi.
   `FLASK_SECRET_KEY`, `XOJI_WEBHOOK_SECRET`, `TASK_SECRET` va owner parolini alohida yarating:
   `python -c "import secrets; print(secrets.token_urlsafe(48))"`.
5. Eski bazani tekshiring: `python xoji_migration.py /home/xojiaka/.../xoji_aka_factory.db`.
6. Yangi papka ichida `python -c "import app; print(app._v8_health)"` bilan importni sinang.
7. Veb ilovani reload qilishdan oldin eski WSGI nusxasini oling. Yangi WSGI misoli:

```python
import os, sys
project = '/home/xojiaka/Xoji-Aka-clone'
os.environ['XOJI_ENV_FILE'] = '/home/xojiaka/xoji-clone.env'
sys.path.insert(0, project)
from app import app as application
```

Web → Virtualenv: yangi virtualenv; Source code/working directory: yangi repo.
Bosh sahifa: https://xojiaka.pythonanywhere.com/ . Korxona login manzili: /xoji-aka/ .

## 2. Backup / Telegram
- Mahalliy baza bo'lsa Supabase'dan ustidan yuklanmaydi. Klon obyektlari
  `xoji-aka-clone-v1/...` ostida; XA SALES va eski `xoji_aka_factory.db` obyekti ustiga yozilmaydi.
- UptimeRobot HTTP monitor: `https://xojiaka.pythonanywhere.com/healthz`.
  Bu faqat mavjudlik monitoringi, hosting uyqu yoki reja limitlarini bekor qilmaydi.
- Zaxira va xabarlar uchun interval monitor yoki tashqi cron:
  `https://xojiaka.pythonanywhere.com/scheduled-tasks/<TASK_SECRET>`.
  Masalan har 5 daqiqada; TASK_SECRET ni ommaga bermang, loglarda ham ehtiyot qiling.
  Har sikl SQLite izchil snapshotining biznes ma’lumotlari hashini tekshiradi.
  Faqat audit_log yoki sqlite_sequence o‘zgarsa upload bo‘lmaydi. Asosiy ma’lumotlar
  yoki sxema o‘zgarsa to‘liq DB (audit jurnali bilan birga) yuklanadi.
  Rejali endpoint har 5 daqiqada chaqiriladi; har POST/GET da internetga backup
  yuborilmaydi. Oxirgi audit-only yozuvlar keyingi biznes backupgacha faqat lokal DBda qoladi.
  Birinchi muvaffaqiyatli backupdan so'ng Supabase'da tenant, schema va platform.db obyektlarini tekshiring.
  Supabase ishlamayotgan bo'lsa /healthz ishlashi mumkin, lekin scheduled endpoint 503 qaytaradi.
- Botni eski tizim o'chirilgach (bir token bir vaqtning o'zida ikki webhookda ishlamaydi) admin panel
  Telegram bot bo'limidan ulang. U webhook sozlaydi, polling emas. Agent suhbatlarining vaqtinchalik
  holati worker qayta ishga tushsa yo'qolishi mumkin. Bitta worker bilan sinab ko'ring.
- PythonAnywhere bepul planidagi tashqi tarmoq ruxsatlari sabab Supabase yoki ImageKit ulanishini
  albatta real hostda sinang. Kod ichida proxy chetlab o'tilmaydi.
- Oldingi katalogdagi mahalliy rasmlar kerak bo'lsa eski `uploads/catalog` tarkibini (faqat rasm
  fayllari) yangi `XOJI_DATA_DIR/uploads/catalog`ga nusxalang. ImageKit URL'lari DBda saqlanadi.

## 3. APK build
Agent/ekspeditor loginida korxona kodi shart emas. Yangi package ID:
- uz.xojiaka.mobile
- uz.xojiaka.admin
- uz.xojiaka.delivery

GitHub Actions signing secrets: `XOJI_KEYSTORE_B64`, `XOJI_STORE_PASSWORD`,
`XOJI_KEY_ALIAS` (keystore generator bilan `xojiaka`), `XOJI_KEY_PASSWORD`.
Generate Xoji Aka Keystore workflow yordamida yangi kalit yarating, uni xavfsiz saqlang;
base64 ko'rinishini secretga qo'ying. Eski XA SALES kalitini ishlatish shart emas.
So'ng Agent/Admin/Ekspeditor workflow'larini alohida `Run workflow` bilan build qiling.
Agent va ekspeditor uchun yangi hisoblarni web paneldan yaratish kerak bo'lishi mumkin.
APK versiya manzili: owner login /xa-sales/login; Agent va delivery versiyalarini
Xoji Aka reposining GitHub Releases manzili bilan e'lon qiling.

## 4. Tekshiruv / cutover
- Jonli bazani almashtirishdan oldin jadval sonlari, qarz jami, buyurtma summasi, mahsulot qoldig'i,
  ishlab chiqarish retseptlari va xomashyo, rasmlar, agentlar va admin loginlarni solishtiring.
- Yangi APK: login, internetli/internetsiz buyurtma, sinxron, tashrif, yetkazish va admin panel.
- Telegram: /start, buyurtma, xabarlar va Excel; rejalashtirilgan backup/restore sinovi.
- Muammo bo'lsa eski WSGI konfiguratsiya va eski baza saqlangan; yangi yozuvlar bo'lganidan keyin
  rollback qilishdan oldin ularni avval alohida eksport qiling.

## Tekshiruv holati
Manba kodi Python sintaksisi va SQLite nusxa olish testlaridan o'tkaziladi.
Bu paket real PythonAnywhere, Telegram, Supabase va GitHub Actions APK build sinovlari o'tgan
degan da'vo emas. Jonli DB nusxasi berilmagan; uning haqiqiy sxemasi deploy oldidan tekshirilishi shart.
