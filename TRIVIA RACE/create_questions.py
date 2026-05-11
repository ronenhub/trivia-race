import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

os.makedirs(r"C:\Users\ronen\Desktop\trivia-race", exist_ok=True)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Questions"

headers = ["Question", "Answer1", "Answer2", "Answer3", "Answer4", "Correct", "Difficulty"]
ws.append(headers)

questions = [
    # Easy - Difficulty 1
    ("מה בירת ישראל?", "ירושלים", "תל אביב", "חיפה", "באר שבע", 1, 1),
    ("כמה ימים יש בשבוע?", "חמישה", "שישה", "שבעה", "שמונה", 3, 1),
    ("מה בירת צרפת?", "לונדון", "ברלין", "פריז", "מדריד", 3, 1),
    ("כמה צבעים בקשת בענן?", "חמישה", "שישה", "שבעה", "שמונה", 3, 1),
    ("כמה רגליים לכלב?", "שתיים", "שלוש", "ארבע", "שש", 3, 1),
    ("מה בירת ספרד?", "ברצלונה", "מדריד", "סביליה", "ולנסיה", 2, 1),
    ("כמה חודשים בשנה?", "עשרה", "אחד עשר", "שנים עשר", "שלושה עשר", 3, 1),
    ("מה הצבע של שמים ביום בהיר?", "ירוק", "כחול", "אדום", "צהוב", 2, 1),
    ("כמה שניות יש בדקה?", "שלושים", "ארבעים וחמש", "שישים", "תשעים", 3, 1),
    ("כמה רגליים לציפור?", "אחת", "שתיים", "שלוש", "ארבע", 2, 1),
    # Medium - Difficulty 2
    ("מי צייר את המונה ליזה?", "מיכלאנג'לו", "לאונרדו דה וינצ'י", "רפאל", "פיקאסו", 2, 2),
    ("מה הנוסחה הכימית של מים?", "CO2", "H2O", "O2", "NaCl", 2, 2),
    ("כמה עצמות יש בגוף האדם הבוגר?", "156", "196", "206", "226", 3, 2),
    ("מי כתב את המחזה המלט?", "דיקנס", "שייקספיר", "טולסטוי", "המינגוויי", 2, 2),
    ("מה הפלנטה הגדולה ביותר במערכת השמש?", "שבתאי", "צדק", "אורנוס", "נפטון", 2, 2),
    ("באיזה שנה התרחשה המהפכה הצרפתית?", "1776", "1789", "1804", "1815", 2, 2),
    ("מה האוקיינוס הגדול ביותר בעולם?", "האטלנטי", "ההודי", "הארקטי", "השקט", 4, 2),
    ("כמה שחקנים בקבוצת כדורגל?", "9", "10", "11", "12", 3, 2),
    ("מה הנהר הארוך ביותר בעולם?", "האמזונס", "המיסיסיפי", "הנילוס", "היאנגצה", 3, 2),
    ("מי המציא את הטלפון?", "אדיסון", "גראהם בל", "מרקוני", "טסלה", 2, 2),
    # Hard - Difficulty 3
    ("מי כתב את המלחמה והשלום?", "דוסטויבסקי", "טולסטוי", "צ'כוב", "גורקי", 2, 3),
    ("באיזה שנה נחת האדם לראשונה על הירח?", "1965", "1967", "1969", "1972", 3, 3),
    ("מה המספר האטומי של זהב?", "47", "79", "82", "92", 2, 3),
    ("מי הציג את תורת היחסות הכללית?", "ניוטון", "איינשטיין", "פלנק", "בוהר", 2, 3),
    ('כמה כוכבים יש בדגל ארה"ב?', "48", "50", "51", "52", 2, 3),
    ("באיזה שנה נפלה חומת ברלין?", "1987", "1989", "1991", "1993", 2, 3),
    ("מי צייר את הלילה הזרוע כוכבים?", "מונה", "רנואר", "ואן גוך", "גוגן", 3, 3),
    ("מה הנוסחה הכימית של חומצה גופריתנית?", "H2SO3", "H2SO4", "HSO4", "H3SO4", 2, 3),
    ("איזה מלחין כתב את הסימפוניה התשיעית?", "מוצרט", "שופן", "בטהובן", "בראהמס", 3, 3),
    ("מה שם הגלקסיה שלנו?", "אנדרומדה", "שביל החלב", "המגלן הגדול", "טריאנגולום", 2, 3),
]

for q in questions:
    ws.append(list(q))

# Header styling
header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
header_fill = PatternFill("solid", start_color="2F5496")
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin = Side(style="thin", color="CCCCCC")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for col in range(1, 8):
    cell = ws.cell(row=1, column=col)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_align
    cell.border = border

# Difficulty fill colors
fills = {
    1: PatternFill("solid", start_color="E2EFDA"),  # light green
    2: PatternFill("solid", start_color="FFF2CC"),  # light yellow
    3: PatternFill("solid", start_color="FCE4D6"),  # light orange/red
}

data_font = Font(name="Arial", size=10)
rtl_align = Alignment(horizontal="right", vertical="center", wrap_text=True)
center_align = Alignment(horizontal="center", vertical="center")

for row_idx in range(2, 32):
    difficulty = ws.cell(row=row_idx, column=7).value
    fill = fills.get(difficulty, PatternFill())
    for col in range(1, 8):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = data_font
        cell.fill = fill
        cell.border = border
        if col in (6, 7):
            cell.alignment = center_align
        else:
            cell.alignment = rtl_align

# Column widths
ws.column_dimensions["A"].width = 42
for col_letter in ["B", "C", "D", "E"]:
    ws.column_dimensions[col_letter].width = 22
ws.column_dimensions["F"].width = 10
ws.column_dimensions["G"].width = 12

ws.row_dimensions[1].height = 22
for r in range(2, 32):
    ws.row_dimensions[r].height = 28

ws.sheet_view.rightToLeft = True

output_path = r"C:\Users\ronen\Desktop\trivia-race\questions_template.xlsx"
wb.save(output_path)
print(f"File saved: {output_path}")
print(f"File exists: {os.path.exists(output_path)}")
print(f"File size: {os.path.getsize(output_path)} bytes")
