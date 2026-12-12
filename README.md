# Quote App

גרסה v5 של אפליקציית הצעות המחיר.

## הפקת Word
- כל בלוק שמסומן ב-"חשב" נכלל באותו מסמך Word.
- כל בלוק נשמר כטבלה נפרדת במסמך, גם אם כמה בלוקים משתמשים באותו מודל התחייבות/תשלום.
- מודלים שאינם קיימים בהצעות המסומנות אינם מוצגים.
- הסיכום הכולל מוצג רק כשיש יותר ממודל התחייבות/תשלום אחד בפועל.

יש להפעיל את האפליקציה דרך שרת HTTP (למשל Live Server) כדי שטמפלט ה-Word ייטען מתיקיית `templates`.


## Excel export
ExcelJS generates a new RTL worksheet based on the Netline quote layout. Each selected commitment/payment combination has its own table, with quantity, costs, customer billing, line gross margin, and formula-driven totals. No sample customer data is embedded. The old workbook in templates is not used by the export.
