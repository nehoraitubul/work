import openpyxl
import sys
import os

def create_input_file(filepath):
    # יצירת קובץ אקסל חדש עבור קלט הנתונים
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Input Data"
    
    # אנו צריכים ליצור לפחות 12 שרשראות (Chains), כל אחת באורך של 3 רשומות ומעלה.
    # פונקציית הגיבוב (Hash Function) מחשבת מודולו 10,000, לכן נשתמש ב-12 סיומות שונות.
    suffixes = [1000, 1500, 2000, 2500, 3000, 3500, 4000, 4500, 5000, 5500, 6000, 6500]
    
    row_num = 1
    for suffix in suffixes:
        for i in range(1, 4): # 3 רשומות לכל שרשרת (כדי להגיע לאורך 3 כמבוקש)
            # יצירת מפתח בן 8 ספרות (Key)
            key = f"{i}000{suffix:04d}"
            # יצירת תוכן בן 22 תווים (Content)
            # נקצץ את המחרוזת ל-22 תווים בדיוק במקרה שהיא ארוכה מדי ונשלים עם x במקרה קצר
            content = f"Data for {key}"[:22].ljust(22, 'x')
            # איחוד המפתח והתוכן לרשומה אחת של 30 תווים
            record = f"{key}{content}" 
            # כתיבת הרשומה לעמודה הראשונה
            sheet.cell(row=row_num, column=1, value=record)
            row_num += 1
            
    wb.save(filepath)
    print(f"נוצר קובץ קלט בנתיב: {filepath}")

def run_simulation(input_path, output_path):
    print("\n--- מתחיל סימולציה ---")
    in_wb = openpyxl.load_workbook(input_path)
    in_sheet = in_wb.active
    
    out_wb = openpyxl.Workbook()
    out_sheet = out_wb.active
    out_sheet.title = "Random Access File"
    
    records = []
    # קריאת נתוני הקלט מהקובץ
    for row in range(1, in_sheet.max_row + 1):
        record = in_sheet.cell(row=row, column=1).value
        # נוודא שהרשומה היא באורך המבוקש (30 תווים)
        if record and len(record) == 30:
            records.append(record)
            
    # עיבוד כל רשומה ושמירתה בקובץ הפלט
    for record in records:
        key_str = record[:8]
        content_str = record[8:]
        key = int(key_str)
        
        # פונקציית גיבוב קלה: לוקחים את מודולו 10,000 של המפתח כדי לקבל כתובת בת 4 ספרות
        address = key % 10000
        # היות ושורות באקסל מתחילות מ-1, במידה והתוצאה היא 0 נמפה אותה לשורה 10,000
        if address == 0:
            address = 10000 
            
        print(f"נקראה רשומה: מפתח={key_str}, תוכן='{content_str}', כתובת גיבוב={address}")
        
        # בדיקה האם הכתובת פנויה בדיסק (קובץ האקסל)
        if out_sheet.cell(row=address, column=1).value is None:
            # השורה פנויה -> הכנסה ישירה למקום
            # עמודה A - מפתח
            out_sheet.cell(row=address, column=1, value=key_str)
            # עמודה C - תוכן (ההנחיות ביקשו שעמודה B תשמש כמצביע)
            out_sheet.cell(row=address, column=3, value=content_str) 
            print(f"  -> הרשומה הוכנסה לכתובת בסיס פנויה: {address}")
        else:
            # התנגשות (Collision) - מציאת השורה הפנויה הבאה וניהול השרשרת
            # 1. חיפוש השורה הפנויה הראשונה בקובץ (מתחילים מלמעלה למטה)
            next_empty = 1
            while out_sheet.cell(row=next_empty, column=1).value is not None:
                next_empty += 1
                
            # 2. מציאת סוף השרשרת הנוכחית על מנת לעדכן את המצביע (Pointer)
            curr_node = address
            while out_sheet.cell(row=curr_node, column=2).value is not None:
                curr_node = int(out_sheet.cell(row=curr_node, column=2).value)
                
            # 3. עדכון עמודה B של הרשומה הקודמת כך שתצביע לשורה הפנויה שמצאנו
            out_sheet.cell(row=curr_node, column=2, value=next_empty)
            
            # 4. שמירת הרשומה החדשה בשורה הפנויה שמצאנו
            out_sheet.cell(row=next_empty, column=1, value=key_str)
            out_sheet.cell(row=next_empty, column=3, value=content_str)
            print(f"  -> התנגשות! הוכנסה לשורת גלישה {next_empty}. עודכן מצביע בשורה {curr_node}")
            
    out_wb.save(output_path)
    print(f"\nקובץ הפלט נשמר בנתיב: {output_path}")

def perform_analytics(output_path):
    print("\n--- אנליטיקה: חישוב אורכי השרשראות ---")
    wb = openpyxl.load_workbook(output_path)
    sheet = wb.active
    
    chains = 0
    total_records = 0
    chain_visuals = []
    
    # סריקה של טווח הכתובות הראשוני לאיתור ראשי שרשראות (Heads)
    for row in range(1, 10001):
        key = sheet.cell(row=row, column=1).value
        if key is not None:
            key_int = int(key)
            # נחשב את הכתובת המקורית של המפתח
            expected_address = key_int % 10000
            if expected_address == 0:
                expected_address = 10000
                
            # אם הרשומה יושבת בכתובת המקורית שלה, אזי היא תחילתה של שרשרת
            if expected_address == row:
                chains += 1
                length = 1
                curr_node = row
                
                content = sheet.cell(row=curr_node, column=3).value
                visual_str = f"[{curr_node}] {content}"
                
                # סריקה לאורך השרשרת בעזרת עמודה B (המצביעים)
                while sheet.cell(row=curr_node, column=2).value is not None:
                    curr_node = int(sheet.cell(row=curr_node, column=2).value)
                    length += 1
                    content = sheet.cell(row=curr_node, column=3).value
                    visual_str += f" -> [{curr_node}] {content}"
                    
                print(f"שרשרת {chains} (מתחילה בשורה {row}, מפתח {key}): אורך = {length}")
                chain_visuals.append(visual_str)
                total_records += length

    print(f"\nסה\"כ שרשראות שנמצאו: {chains}")
    print(f"סה\"כ רשומות בכלל השרשראות: {total_records}")
    
    print("\n--- תצוגה ויזואלית של השרשראות ---")
    for visual in chain_visuals:
        print(visual)
        
    return chain_visuals

if __name__ == "__main__":
    original_stdout = sys.stdout
    # אנחנו מפנים את הפלט לקובץ logs.txt בקידוד UTF-8 כפי שהתבקש
    log_file = open("logs.txt", "w", encoding="utf-8")
    sys.stdout = log_file
    
    input_file = "input_data.xlsx"
    output_file = "output_disk.xlsx"
    create_input_file(input_file)
    run_simulation(input_file, output_file)
    chain_visuals = perform_analytics(output_file)
    
    sys.stdout = original_stdout
    log_file.close()
    
    # הדפסה ל-CLI כפי שהתבקש
    print("\n--- תצוגה ויזואלית של השרשראות ---")
    for visual in chain_visuals:
        print(visual)
