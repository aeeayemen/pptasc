# محول العروض التقديمية القابلة للتعديل | PPTX Editable Converter

تطبيق سطح مكتب لنظام ويندوز يقوم بتحويل عروض PowerPoint المبنية على الصور (Image-based `.pptx`) إلى شرائح PowerPoint أصلية قابلة للتعديل بالكامل مع دعم اللغة العربية (RTL) والخطوط المثبتة على ويندوز.

A Windows desktop application that converts image-based PowerPoint (`.pptx`) decks into fully editable native PowerPoint slides with Arabic RTL support and any Windows font.

---

## المميزات الرئيسية | Key Features

- **عمل محلي 100% بدون إنترنت (Offline Python Mode):**
  - لا يتطلب أي مفتاح API أو اتصال بالإنترنت عند ترك حقل المفتاح فارغاً.
  - يستخدم `Windows.Media.Ocr` (WinRT) لاستخراج النصوص العربية والإنجليزية بدقة، و`OpenCV` لاكتشاف الخلفيات والبطاقات والفواصل وقص الأيقونات والرسومات كصور شفافة `RGBA`.
- **وضع الذكاء الاصطناعي الاختياري (Optional BYOK AI):**
  - يدعم **Gemini API** أو **OpenAI-Compatible Vision API** باستخدام مفتاحك الخاص (اختياري تماماً) مع خيار الرجوع التلقائي للوضع المحلي عند فشل الاتصال.
- **اختيار أي خط من ويندوز أو خط مخصص:**
  - قائمة منسدلة قابلة للكتابة تضم جميع الخطوط المثبتة على نظام ويندوز، مع تطبيق تلقائي لـ **Bold** على العناوين و**Regular** على النصوص.
- **دعم كامل لاتجاه اليمين لليسار (RTL):**
  - خيار تفعيل `RTL` (مفعّل افتراضياً) لضبط اتجاه الفقرات العربية بشكل سليم داخل PowerPoint.
- **واجهة سهلة الاستخدام:**
  - سحب وإفلات (Drag & Drop) أو اختيار ملف `.pptx`، شريط تقدم، سجل حالة مباشر لكل شريحة، زر إلغاء، وحفظ تلقائي للإعدادات في `config.json`.

---

## التشغيل السريع | Quick Start

### 1. تثبيت المتطلبات | Install Dependencies
```bat
pip install -r requirements.txt
```
> **ملاحظة:** مكتبة `tkinterdnd2` اختيارية لتفعيل السحب والإفلات المباشر؛ إذا لم تكن مثبتة سيعمل التطبيق بسلاسة عبر النقر لاختيار الملف.

### 2. تشغيل التطبيق | Run the App
انقر نقراً مزدوجاً على **`run.bat`** أو شغّل:
```bat
python app.py
```

---

## التحويل إلى ملف تنفيذي مستقل (.exe) | Build Standalone EXE

يمكنك حزم التطبيق في ملف `.exe` واحد عبر تشغيل:
```bat
build_exe.bat
```
سيتم إنشاء الملف الناتج في:
`dist\PPTX_Editable_Converter.exe`

---

## هيكل المشروع | Project Structure

```text
pptx_converter_app/
├── app.py              # واجهة سطح المكتب الحديثة (Tkinter / ttk)
├── assets/
│   ├── logo.png        # شعار التطبيق (256x256)
│   └── app.ico         # أيقونة ويندوز متعددة الأحجام
├── run.bat             # تشغيل سريع بدون نافذة أوامر (pythonw.exe)
├── build_exe.bat       # بناء ملف .exe مستقل بأيقونة التطبيق عبر PyInstaller
├── requirements.txt    # الحزم المطلوبة
├── config.json         # ملف الإعدادات المحفوظة تلقائياً (ينشأ عند التشغيل)
└── core/
    ├── config.py           # الإعدادات وقائمة خطوط ويندوز
    ├── extractor.py        # استخراج صور الشرائح بالترتيب
    ├── python_analyzer.py  # المحلل المحلي 100% (OCR + OpenCV)
    ├── ai_analyzer.py      # محلل BYOK AI (Gemini / OpenAI)
    ├── pptx_builder.py     # بناء ملف PPTX القابل للتعديل
    ├── pipeline.py         # تنسيق مسار التحويل والإلغاء
    └── schema.py           # نماذج البيانات
```
