سنام — الحزمة الكاملة (واجهة + GAS)

المحتويات:
- index.html — اللوحة الرئيسية (روابط لجميع الصفحات)
- attendance_updated.html — صفحة التحضير (استعملها أو غيّر اسمها إلى attendance.html)
- verify_admin.html — لوحة توثيق الأجهزة للمشرف (عدّ تنازلي ملوّن + وسم تلقائي "منتهي")
- coverage_plus.html — نموذج طلب التغطية (إرسال للمشرف + OTP + deviceId + عرض الطلبات)
- coverage_admin.html — إدارة طلبات التغطية (جدول)
- coverage_admin_list.html — إدارة طلبات التغطية (قائمة/بطاقات مناسبة للجوال)
- violations.html — صفحة المخالفات (إن رغبت استخدامها)
- styles.css — الهوية البصرية
- logo.png — الشعار
- attendance.js — سكربت تحضير قديم (للمرجع) — الصفحة المحدثة تحتوي JS مدمج
- code.gs — كود Apps Script كامل

خطوات الإعداد السريعة:
1) افتح code.gs في مشروع Google Apps Script جديد ⇢ Deploy ⇢ Web App واحصل على رابط الويب.
2) افتح جميع ملفات HTML التالية وعدّل السطر في الأعلى ليشير إلى رابط الويب:
   window.SANAM_CONFIG = { WEB_APP_URL: "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec" };
   (الملفات: index.html, attendance_updated.html, verify_admin.html, coverage_plus.html, coverage_admin.html, coverage_admin_list.html)
3) ارفع ملفات HTML + styles.css + logo.png على الاستضافة لديك.
4) افتح index.html كبوابة رئيسية.
5) في Apps Script (اختياري) ضع مفاتيح واتساب في Script Properties:
   - WA_TOKEN
   - WA_PHONE_ID
   ويمكن وضع قائمة المشرفين في ورقة "إعدادات" بالأعمدة: [type, value] حيث type = email أو wa.
6) أول تشغيل لأي Endpoint سيُنشئ أوراق Google Sheets تلقائيًا بعناوين الأعمدة.
7) لضمان التحقق الجغرافي ومنع التكرار، استخدم attendance_updated.html بدل النسخة القديمة.

تاريخ الحزمة: 2025-10-19T01:06:03
