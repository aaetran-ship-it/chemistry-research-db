# قاعدة بيانات أبحاث أعضاء قسم الكيمياء – جامعة نجران

قاعدة بيانات لمنشورات أعضاء هيئة التدريس بقسم الكيمياء للفترة 2016–2026.

## الملفات
| الملف | المحتوى |
|---|---|
| `data/قاعدة_أبحاث_قسم_الكيمياء.xlsx` | ملف Excel: الأبحاث، ملخص الأعضاء، التوزيع حسب السنة، المجلات، المنهجية |
| `data/publications.csv` | جدول الأبحاث بصيغة CSV |
| `data/patents.json` | براءات الاختراع لأعضاء القسم (2016–2026) |
| `data/patents_pre2016.json` | براءات سابقة قبل 2016 |
| `data/raw/` | البيانات الخام من OpenAlex لكل عضو |
| `scripts/members.py` | قائمة الأعضاء وربطها بمعرّفات OpenAlex (عدّلها لإضافة عضو أو تصحيح مطابقة) |
| `scripts/fetch_openalex.py` | تنزيل الأبحاث من OpenAlex |
| `scripts/build_excel.py` | بناء ملف Excel وملف CSV |

## الحقول
اسم العضو، المرتبة، عنوان البحث، سنة النشر، المجلة، تصنيف المجلة (Q1–Q4 من SCImago)، عدد الاقتباسات، نوع النشر، الناشر، ISSN، عدد المؤلفين، ترتيب العضو بين المؤلفين، الانتماء لجامعة نجران، رابط DOI.

## التحديث
يعمل GitHub Action (`.github/workflows/update.yml`) أول كل شهر لتحديث الأبحاث والاقتباسات، ويمكن تشغيله يدويًا من تبويب **Actions**.

محليًا:
```bash
pip install -r requirements.txt
python scripts/fetch_openalex.py
python scripts/build_excel.py
```

## ملاحظات
- المصدر هو [OpenAlex](https://openalex.org) لأن Google Scholar لا يتيح الاستخراج الآلي. أرقام الاقتباسات أقل عادة من Google Scholar.
- تصنيف Q1–Q4 من SCImago (أفضل ربع للمجلة)، محفوظ في `data/quartiles.json`. لإضافة سنة جديدة: نزّل ملف السنة من scimagojr.com ثم شغّل `python scripts/build_quartiles.py "scimagojr 2026.csv"` ثم `python scripts/build_excel.py`.
- المطابقة بين الأسماء العربية والملفات البحثية يدوية؛ الحالات المرجّحة موضّحة في `scripts/members.py`.
