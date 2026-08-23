# מדד רמת החיים האישי — Streamlit App

גרסת Streamlit של מחשבון מדד כוח הקניה האישי, בנויה על אותה לוגיקת חישוב
מהתוכנה המקומית (Tkinter), עטופה בממשק ווב.

## על הפרויקט

הפרויקט בוחן האם מדד המחירים לצרכן מספר את סיפור יוקר המחיה של כל משקי
הבית באותה מידה. החישוב משלב דפוסי צריכה משוקללים של קבוצות אוכלוסייה,
שינויי מחירים לפי סעיפי צריכה ושינויי הכנסה, כדי לבנות מדד מחירים אישי
ומדד כוח קניה אישי.

האתר הציבורי של הפרויקט:
[personal-living-standard-index.streamlit.app](https://personal-living-standard-index.streamlit.app/)

העבודה המחקרית המלאה נמצאת כאן:
[docs/research/final_research_report.pdf](docs/research/final_research_report.pdf)

## מבנה התיקייה

- `streamlit_app.py` — ממשק המשתמש (Streamlit).
- `calc.py` — לוגיקת החישוב (זהה לתוכנה המקומית, ללא תלות ב-Tkinter).
- `outputs/living_standard_panel_2012_2026/...xlsx` — קובץ נתוני הבסיס.
- `docs/research/final_research_report.pdf` — העבודה המחקרית המסכמת.
- `requirements.txt` — התלויות הדרושות.

## הרצה מקומית

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

האפליקציה תיפתח בדפדפן בכתובת `http://localhost:8501`.

## פריסה ל-Streamlit Community Cloud

1. מעלים את כל תוכן התיקייה הזו ל-repository חדש ב-GitHub (כולל תיקיית
   `outputs/`).
2. נכנסים ל-[share.streamlit.io](https://share.streamlit.io) ומתחברים עם
   חשבון GitHub.
3. לוחצים על **New app**, בוחרים את ה-repository, את הענף (`main`), ואת
   הקובץ הראשי: `streamlit_app.py`.
4. לוחצים **Deploy**. אחרי דקה-שתיים האתר יהיה זמין בכתובת ציבורית.

## פרטיות

הקלט שהמשתמש מזין אינו נשמר בשום מקום קבוע — כל חישוב מתבצע בזיכרון של
הסשן בלבד, וקובץ האקסל שנוצר מוצג להורדה ישירה מהדפדפן.
