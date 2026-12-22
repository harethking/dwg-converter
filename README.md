# خادم تحويل ZIGRAX CAD

| المسار | يحوّل |
|---|---|
| `POST /convert` | DWG إلى DXF |
| `POST /pdf-to-docx` | PDF إلى Word (عربي، جداول، صور) |
| `POST /docx-to-pdf` | Word إلى PDF |
| `POST /to-pdf` | Word وPowerPoint وExcel (الجديد والقديم) إلى PDF |
| `GET /health` | النسخة والمسارات المتوفرة |

- الملف ينرسل بحقل اسمه `file`، والحد 50 ميغابايت (يتغير بمتغير `MAX_MB`).
- كل ملف ينحذف مباشرة بعد التحويل، والتحويلات تمشي وحدة وحدة حتى تكفي ذاكرة 512 ميغابايت.
- إذا حطيت `API_KEY` بإعدادات Render لازم نفس القيمة بالتطبيق.
- الفحص: `npm test http://localhost:3000 مجلد_العينات`
