# سنتر البطل التعليمي

تطبيق إدارة السنتر: الواجهة هنا (GitHub Pages) والبيانات في Google Sheets عن طريق Apps Script.

## 1) السيرفر (Apps Script)
1. افتح الشيت، ثم Extensions > Apps Script.
2. الصق `apps-script/Code.gs`، وأضف ملف HTML اسمه `Index` والصق فيه `apps-script/Index.html`.
3. شغّل الدالة `setup` ووافق على الصلاحيات (بتشمل إرسال إيميلات التذكير).
4. Deploy > New deployment > Web app: Execute as **Me**، Who has access **Anyone**. انسخ الرابط (بينتهي بـ `/exec`).

## 2) الموبايل (GitHub Pages)
1. افتح `config.js` وضع رابط `/exec` مكان النص الموجود.
2. اعمل Repository جديد على GitHub وارفع الملفات: `index.html` و`config.js` و`manifest.json` و`sw.js` و`icon-192.png` و`icon-512.png` (فولدر `apps-script` اختياري للنسخ الاحتياطي).
3. Settings > Pages > Deploy from a branch > main / root.
4. افتح `https://USERNAME.github.io/REPO/` على الموبايل:
   - أندرويد (Chrome): القائمة ⋮ > Install app / Add to Home screen.
   - آيفون (Safari): مشاركة > Add to Home Screen.

## 3) تذكير قبل الحصة بساعتين
اكتب إيميل كل مستخدم من تاب المستخدمين. التذكير بيوصل بالإيميل (المدرس لحصصه، والمدير والمشرف لكل الحصص). `setup` بيعمل الجدولة تلقائياً.

## تنبيهات
- غيّر الرقم السري الافتراضي `135790` فوراً، خصوصاً لو المستودع Public.
- بعد أي تعديل في `Index.html` انسخه لـ `github-pwa/index.html` مع إضافة سطور الـ PWA، أو اطلب نسخة جاهزة.
