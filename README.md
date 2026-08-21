# Quote App

גרסה v5 של אפליקציית הצעות המחיר.

## הפקת Word
- כל בלוק שמסומן ב-"חשב" נכלל באותו מסמך Word.
- כל בלוק נשמר כטבלה נפרדת במסמך, גם אם כמה בלוקים משתמשים באותו מודל התחייבות/תשלום.
- מודלים שאינם קיימים בהצעות המסומנות אינם מוצגים.
- הסיכום הכולל מוצג רק כשיש יותר ממודל התחייבות/תשלום אחד בפועל.

יש להפעיל את האפליקציה דרך שרת HTTP (למשל Live Server) כדי שטמפלט ה-Word ייטען מתיקיית `templates`.


## Excel Template
Excel export now creates a real .xlsx file from `templates/Quote-Template.xlsx` using ExcelJS. Only models present in selected quote blocks are exported, on one RTL worksheet.
