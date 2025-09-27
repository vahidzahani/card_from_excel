import tkinter as tk
from tkinterdnd2 import TkinterDnD, DND_FILES
import openpyxl
import re

# نگاشت ارقام فارسی/عربی به لاتین
ARABIC_NUM_MAP = {
    '۰':'0','۱':'1','۲':'2','۳':'3','۴':'4','۵':'5','۶':'6','۷':'7','۸':'8','۹':'9',
    '٠':'0','١':'1','٢':'2','٣':'3','٤':'4','٥':'5','٦':'6','٧':'7','٨':'8','٩':'9'
}

def normalize_digits(s: str) -> str:
    return ''.join(ARABIC_NUM_MAP.get(ch, ch) for ch in s)

def extract_from_token(token: str):
    token = normalize_digits(token)
    digits_only = re.sub(r'\D', '', token)
    results = []
    if len(digits_only) >= 16:
        for i in range(len(digits_only) - 16 + 1):
            results.append(digits_only[i:i+16])
    return results

def extract_16_digit_numbers_from_line(line: str):
    tokens = re.split(r'\s+', line.strip())
    extracted = []
    for t in tokens:
        if not t:
            continue
        extracted.extend(extract_from_token(t))
    return extracted

def process_file(file_path):
    try:
        wb = openpyxl.load_workbook(file_path)
        sheet = wb.active

        data = []
        all_cards = []  # شامل تکراری‌ها

        for cell in sheet['A']:
            if cell.value is None:
                continue
            line = str(cell.value)
            data.append(line)

            found = extract_16_digit_numbers_from_line(line)
            all_cards.extend(found)

        # ذخیرهٔ خطوط اصلی
        with open("export_all.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(data))

        # ذخیرهٔ شماره‌های کارت (همه، حتی تکراری)
        with open("card.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(all_cards))

        # ذخیرهٔ نسخه یکتا کارت‌ها
        unique_cards = sorted(set(all_cards))
        with open("card_uniq.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(unique_cards))

        status_label.config(text=f"✅ آماده: {len(data)} خط؛ {len(all_cards)} کارت استخراج‌شده؛ {len(unique_cards)} کارت یکتا")
    except Exception as e:
        status_label.config(text=f"❌ خطا: {e}")

def drop(event):
    file_path = event.data.strip("{}")
    process_file(file_path)

# رابط گرافیکی
root = TkinterDnD.Tk()
root.title("Excel -> vahid.txt, card.txt & card_uniq.txt")
root.geometry("600x220")

label = tk.Label(root, text="📂 فایل اکسل را اینجا بکشید و رها کنید", font=("Arial", 14))
label.pack(pady=30)

status_label = tk.Label(root, text="", fg="blue", font=("Arial", 12))
status_label.pack(pady=10)

label.drop_target_register(DND_FILES)
label.dnd_bind('<<Drop>>', drop)

root.mainloop()
