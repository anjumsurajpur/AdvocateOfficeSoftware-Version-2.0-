import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import os
import sys
import shutil
import urllib.parse
import webbrowser
from datetime import datetime
from PIL import Image, ImageTk
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from tkcalendar import Calendar  

# ─── 🔤 [ADVANCED HINDI TRANSLITERATION ENGINE] ───
HINDI_MODE_ACTIVE = False  

def transliterate_to_hindi(text):
    word = text.lower().strip()
    if not word:
        return text
        
    direct_words = {
        "shri": "श्री", "shree": "श्री", "shri.": "श्री", "mister": "श्री",
        "kumar": "कुमार", "kmr": "कुमार", "singh": "सिंह", "sngh": "सिंह",
        "aaj": "आज", "aj": "आज", "prati": "प्रति", "prtee": "प्रति", 
        "vinod": "विनोद", "vs": "विरुद्ध", "v/s": "विरुद्ध",
        "biruddh": "विरुद्ध", "anam": "बनाम", "banam": "बनाम",
        "sahab": "साहब", "order": "आदेश", "kes": "केस", "case": "केस",
        "surajpur": "सूरजपुर", "nyayalay": "न्यायालय", "peshi": "पेशी", 
        "advocate": "अधिवक्ता", "court": "न्यायालय", "ram": "राम", "shyam": "श्याम",
        "kashyap": "कश्यप", "ji": "जी", "sharma": "शर्मा", "verma": "वर्मा"
    }
    
    if word in direct_words:
        return direct_words[word]
        
    vowels = {
        'ai': 'ै', 'au': 'ौ', 'aa': 'ा', 'ee': 'ी', 'oo': 'ू', 'ae': 'े',
        'a': 'ा', 'i': 'ि', 'u': 'ु', 'e': 'े', 'o': 'ो'
    }
    consonants = {
        'kh': 'ख', 'gh': 'घ', 'ch': 'च', 'chh': 'छ', 'jh': 'झ', 'th': 'थ', 
        'dh': 'ध', 'bh': 'भ', 'sh': 'श', 'shh': 'ष', 'gy': 'ज्ञ', 'ks': 'क्ष',
        'k': 'क', 'g': 'ग', 'j': 'ज', 't': 'त', 'd': 'द', 'n': 'न', 
        'p': 'प', 'f': 'फ', 'b': 'ब', 'm': 'म', 'y': 'य', 'r': 'र', 
        'l': 'ल', 'v': 'व', 'w': 'व', 'h': 'ह', 's': 'स', 'z': 'ज़'
    }
    
    res = ""
    i = 0
    while i < len(word):
        if i + 2 <= len(word) and word[i:i+2] in consonants:
            res += consonants[word[i:i+2]]
            i += 2
        elif word[i] in consonants:
            res += consonants[word[i]]
            i += 1
        elif i + 2 <= len(word) and word[i:i+2] in vowels:
            res += vowels[word[i:i+2]]
            i += 2
        elif word[i] in vowels:
            res += vowels[word[i]]
            i += 1
        else:
            res += word[i]
            i += 1
            
    if res.startswith('ा'): res = 'आ' + res[1:]
    if res.startswith('ि'): res = 'इ' + res[1:]
    if res.startswith('ु'): res = 'उ' + res[1:]
    if res.startswith('े'): res = 'ए' + res[1:]
    if res.startswith('ो'): res = 'ओ' + res[1:]
    
    res = res.replace("ाा", "ा").replace("िि", "ी")
    return res

def toggle_hindi_mode(event=None):
    global HINDI_MODE_ACTIVE
    HINDI_MODE_ACTIVE = not HINDI_MODE_ACTIVE
    if HINDI_MODE_ACTIVE:
        lbl_status_mode.config(text="⌨️ लाइव हिंदी टाइपिंग: चालू (Hindi Mode Active)", bg="#28a745")
    else:
        lbl_status_mode.config(text="⌨️ लाइव हिंदी टाइपिंग: बंद (English Mode Active)", bg="#6c757d")

def enable_hindi_typing(entry_widget):
    def on_space(event):
        if not HINDI_MODE_ACTIVE:
            return  
        current_text = entry_widget.get()
        cursor_pos = entry_widget.index(tk.INSERT)
        text_up_to_cursor = current_text[:cursor_pos]
        words = text_up_to_cursor.split()
        
        if words:
            last_word = words[-1]
            if any(c.isalpha() for c in last_word):
                hindi_word = transliterate_to_hindi(last_word)
                start_idx = text_up_to_cursor.rfind(last_word)
                new_text = current_text[:start_idx] + hindi_word + current_text[cursor_pos:]
                entry_widget.delete(0, tk.END)
                entry_widget.insert(0, new_text)
                entry_widget.icursor(start_idx + len(hindi_word))
    entry_widget.bind("<space>", on_space)
    entry_widget.bind("<Key-F12>", toggle_hindi_mode)

# ─── 🏛️ [ASSET PATH ENGINE] ───
def get_asset_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    current_dir = os.path.dirname(os.path.abspath(__file__))
    primary_path = os.path.join(current_dir, relative_path)
    if os.path.exists(primary_path):
        return primary_path
    return os.path.join(os.path.abspath("."), relative_path)

# ─── 💾 [DATABASE ENGINE] ───
APP_DATA_DIR = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), "AdvocateOfficeSoftwareData")
if not os.path.exists(APP_DATA_DIR): os.makedirs(APP_DATA_DIR)

db_path = os.path.join(APP_DATA_DIR, "cases.db")
DOCS_DIR = os.path.join(APP_DATA_DIR, "uploaded_docs")
if not os.path.exists(DOCS_DIR): os.makedirs(DOCS_DIR)

def get_db(): return sqlite3.connect(db_path)

def init_db():
    conn = get_db(); cur = conn.cursor()
    cur.execute('''CREATE TABLE IF NOT EXISTS cases 
                  (id INTEGER PRIMARY KEY AUTOINCREMENT, file_no TEXT, case_no TEXT, court TEXT, 
                   party TEXT, party_mob TEXT, adv TEXT, prev TEXT, next TEXT, fees TEXT, 
                   fees_paid TEXT, remark TEXT, doc_path TEXT, status TEXT DEFAULT 'Pending')''')
    cur.execute('''CREATE TABLE IF NOT EXISTS history 
                  (id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER, h_date TEXT, action TEXT)''')
    cur.execute('''CREATE TABLE IF NOT EXISTS profile 
                  (id INTEGER PRIMARY KEY, name TEXT, mobile TEXT, address TEXT)''')
    try: cur.execute("ALTER TABLE cases ADD COLUMN status TEXT DEFAULT 'Pending'")
    except sqlite3.OperationalError: pass
    try: cur.execute("ALTER TABLE cases ADD COLUMN fees_paid TEXT")
    except sqlite3.OperationalError: pass
    cur.execute("UPDATE cases SET status='Pending' WHERE status IS NULL OR status=''")
    cur.execute("SELECT id FROM profile WHERE id=1")
    if not cur.fetchone():
        cur.execute("INSERT INTO profile (id, name, mobile, address) VALUES (1, 'ATTAULLAH ADHIWAKTA', '9926147732', 'surajpur')")
    conn.commit(); conn.close()
init_db()

# ─── 🪟 [CENTER WINDOW ENGINE] ───
def center_window(win, w, h):
    win.update_idletasks()
    screen_width = win.winfo_screenwidth()
    screen_height = win.winfo_screenheight()
    x = (screen_width // 2) - (w // 2)
    y = (screen_height // 2) - (h // 2) - 40 
    if y < 10: y = 10  
    win.geometry(f'{w}x{h}+{x}+{y}')

# ─── 📅 [POP-UP CALENDAR] ───
def open_peshi_calendar():
    cal_win = tk.Toplevel(root); cal_win.title("कार्यालय पेशी कैलेंडर"); center_window(cal_win, 500, 460); cal_win.grab_set()
    tk.Label(cal_win, text="📅 पेशी कैलेंडर व्यू", font=("Arial", 16, "bold"), fg="#00264d", pady=10).pack()
    curr_date = datetime.now()
    cal = Calendar(cal_win, selectmode='day', font=("Arial", 12), year=curr_date.year, month=curr_date.month, day=curr_date.day, date_pattern='dd-mm-yyyy')
    cal.pack(pady=10, fill="both", expand=True, padx=15)
    
    def check_cases_on_date():
        selected_dt = cal.get_date()  
        dt_dash = selected_dt.replace('/', '-')
        dt_slash = selected_dt.replace('-', '/')
        try:
            parsed_dt = datetime.strptime(dt_dash, "%d-%m-%Y")
            dt_dash_short = parsed_dt.strftime("%d-%m-%Y").lstrip("0").replace("-0", "-")
            dt_slash_short = parsed_dt.strftime("%d/%m/%Y").lstrip("0").replace("/0", "/")
        except:
            dt_dash_short = dt_dash; dt_slash_short = dt_slash

        c = get_db(); cur = c.cursor(); all_pending = cur.execute("SELECT * FROM cases WHERE status='Pending'").fetchall(); c.close()
        matched_rows = []
        for row in all_pending:
            next_date_val = str(row[8]).strip() if row[8] else ""
            clean_next = next_date_val.replace('/', '-').replace(' ', '')
            targets = [dt_dash, dt_slash, dt_dash_short, dt_slash_short, dt_dash.replace('-0', '-'), dt_slash.replace('/0', '/')]
            if any(t in next_date_val or t in clean_next for t in targets): matched_rows.append(row)
                
        cal_win.destroy()
        root.after(100, lambda: display_diary_window(matched_rows, f"पेशी सूची दिनांक: {selected_dt}"))
    tk.Button(cal_win, text="🔍 इस तारीख की पेशी देखें", font=("Arial", 13, "bold"), bg="#17a2b8", fg="white", command=check_cases_on_date, pady=8, cursor="hand2").pack(pady=12)

def pick_date(entry_field):
    cal_win = tk.Toplevel(); cal_win.title("तारीख चुनें"); center_window(cal_win, 350, 320); cal_win.grab_set()
    curr_date = datetime.now()
    cal = Calendar(cal_win, selectmode='day', font=("Arial", 11), year=curr_date.year, month=curr_date.month, day=curr_date.day, date_pattern='dd-mm-yyyy')
    cal.pack(pady=10, fill="both", expand=True)
    def select_and_close():
        entry_field.delete(0, tk.END); entry_field.insert(0, cal.get_date()); cal_win.destroy()
    tk.Button(cal_win, text="✔️ तारीख सेट करें", font=("Arial", 12, "bold"), bg="#28a745", fg="white", command=select_and_close, pady=5).pack(pady=5)

# ─── 🪟 [CUSTOM DIALOGS] ───
def custom_askyesno(title, message):
    dialog = tk.Toplevel(root); dialog.overrideredirect(True); dialog.configure(bg="#ffffff", highlightbackground="#00264d", highlightthickness=3); center_window(dialog, 580, 240); dialog.grab_set()
    result = {"value": False}
    header_bar = tk.Frame(dialog, bg="#00264d", height=40); header_bar.pack(fill="x", side="top")
    tk.Label(header_bar, text=f"💬 {title}", font=("Arial", 13, "bold"), fg="gold", bg="#00264d").pack(side="left", padx=15, pady=8)
    msg_frame = tk.Frame(dialog, bg="#ffffff"); msg_frame.pack(expand=True, fill="both", padx=20, pady=15)
    tk.Label(msg_frame, text=message, font=("Georgia", 14, "bold"), bg="#ffffff", fg="#222222", wraplength=520, justify="center").pack(expand=True)
    btn_frame = tk.Frame(dialog, bg="#f1f3f5", height=60); btn_frame.pack(fill="x", side="bottom")
    
    def on_yes(): result["value"] = True; dialog.destroy()
    def on_no(): result["value"] = False; dialog.destroy()
    tk.Button(btn_frame, text=" हाँ (Send) ", font=("Arial", 12, "bold"), bg="#25D366", fg="white", width=14, bd=0, cursor="hand2", command=on_yes).pack(side="left", padx=60, pady=12, expand=True)
    tk.Button(btn_frame, text=" नहीं (Cancel) ", font=("Arial", 12, "bold"), bg="#dc3545", fg="white", width=14, bd=0, cursor="hand2", command=on_no).pack(side="right", padx=60, pady=12, expand=True)
    dialog.wait_window(dialog)
    return result["value"]

def custom_showinfo(title, message):
    dialog = tk.Toplevel(root); dialog.overrideredirect(True); dialog.configure(bg="#ffffff", highlightbackground="#00264d", highlightthickness=3); center_window(dialog, 520, 220); dialog.grab_set()
    header_bar = tk.Frame(dialog, bg="#00264d", height=40); header_bar.pack(fill="x", side="top")
    tk.Label(header_bar, text=f"✨ {title}", font=("Arial", 13, "bold"), fg="gold", bg="#00264d").pack(side="left", padx=15, pady=8)
    msg_frame = tk.Frame(dialog, bg="#ffffff"); msg_frame.pack(expand=True, fill="both", padx=20, pady=15)
    tk.Label(msg_frame, text=message, font=("Georgia", 15, "bold"), bg="#ffffff", fg="#00264d", wraplength=460, justify="center").pack(expand=True)
    btn_frame = tk.Frame(dialog, bg="#f1f3f5", height=50); btn_frame.pack(fill="x", side="bottom")
    tk.Button(btn_frame, text=" ठीक है (OK) ", font=("Arial", 12, "bold"), bg="#007bff", fg="white", width=16, bd=0, cursor="hand2", command=dialog.destroy).pack(pady=10)
    dialog.wait_window(dialog)

# ─── 📲 [WHATSAPP NOTIFICATION] ───
def send_whatsapp_notice(phone_num, next_date, party_name, custom_note):
    if not phone_num or len(phone_num.strip()) < 10: return 
    clean_phone = phone_num.strip().replace(" ", "").replace("-", "").replace("+", "")
    if len(clean_phone) == 10: clean_phone = "91" + clean_phone  
    
    base_message = f"*सादर अवगत हों कि आपके प्रकरण \"{party_name.strip()}\" की आगामी पेशी दिनांक {next_date} को नियत है।*"
    if custom_note.strip(): base_message += f" \n📱 _*• विशेष निर्देश:*_ *{custom_note.strip()}*"
    encoded_msg = urllib.parse.quote(base_message)
    app_uri = f"whatsapp://send?phone={clean_phone}&text={encoded_msg}"
    try: os.startfile(app_uri)
    except Exception: webbrowser.open(f"https://web.whatsapp.com/send?phone={clean_phone}&text={encoded_msg}")

# ─── 🖨️ [EXCEL PRINT ENGINE - FILTER ARROWS ENABLED + NO EDIT] ───
def print_list(data_rows, title):
    hindi_title = title.replace("Case", "प्रकरण").replace("case", "प्रकरण")
    f_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"{hindi_title}", filetypes=[("Excel Files", "*.xlsx")])
    if f_path:
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = "प्रकरण सूची"; ws.views.sheetView[0].showGridLines = True
        
        title_font = Font(name="Arial", size=16, bold=True, color="FFFFFF")
        header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        data_font = Font(name="Arial", size=11)
        title_fill = PatternFill(start_color="00264d", end_color="00264d", fill_type="solid")
        header_fill = PatternFill(start_color="333333", end_color="333333", fill_type="solid")
        thin_side = Side(border_style="thin", color="CCCCCC")
        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        
        ws.merge_cells("A1:I1")
        ws["A1"] = hindi_title
        ws["A1"].font = title_font
        ws["A1"].fill = title_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 40
        
        headers = ["क्र० सं०", "फ़ाइल संख्या", "केस नं०", "न्यायालय", "पक्षकार का नाम", "पिछली तिथि", "अगली तिथि", "कार्यवाही", "टिप्पणी"]
        for col_num, header_text in enumerate(headers, 1):
            cell = ws.cell(row=2, column=col_num, value=header_text)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_all
        ws.row_dimensions[2].height = 25
        
        last_row = len(data_rows) + 2
        
        for i, r in enumerate(data_rows, 3):
            ws.cell(row=i, column=1, value=i-2).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=i, column=2, value=r[1]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=i, column=3, value=r[2]).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=i, column=4, value=r[3]).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=i, column=5, value=r[4]).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=i, column=6, value=r[7]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=i, column=7, value=r[8]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=i, column=8, value=r[11]).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=i, column=9, value="").alignment = Alignment(horizontal="left", vertical="center")
            
            for col_num in range(1, 10):
                cell = ws.cell(row=i, column=col_num)
                cell.font = data_font
                cell.border = border_all
            ws.row_dimensions[i].height = 22
            
        widths_map = {'A': 11, 'B': 16, 'C': 18, 'D': 22, 'E': 45, 'F': 14, 'G': 14, 'H': 18, 'I': 18}
        for col_letter, width in widths_map.items(): ws.column_dimensions[col_letter].width = width

        # 🎯 [FILTER ARROW MAGIC]
        # यह लाइन एक्सेल में ऑटो-फिल्टर (तीर का निशान 🔽) अपने आप लगा देगी!
        ws.auto_filter.ref = f"A2:I{last_row}"
            
        # 🔐 [ADVANCED SHEET PROTECTION MECHANISM]
        # शीट एडिट होने से बचेगी, लेकिन फ़िल्टर तीर का इस्तेमाल किया जा सकेगा।
        ws.protection.sheet = True
        ws.protection.password = "lawyer"
        ws.protection.autoFilter = False  # 🎯 फिल्टर (तीर 🔽) उपयोग करने की अनुमति देता है
        ws.protection.sort = False        # 🎯 सॉर्ट (A to Z) उपयोग करने की अनुमति देता है
        
        wb.save(f_path)
        try:
            os.startfile(f_path)
        except Exception as e:
            messagebox.showinfo("Auto-Open", "फ़ाइल सुरक्षित हो गई है, परंतु एक्सेल स्वचालित रूप से नहीं खुल सका।")

# ─── 📜 [HISTORY WINDOW] ───
def open_history(case_id, party_name):
    h_win = tk.Toplevel(root); h_win.title(f"History: {party_name}"); center_window(h_win, 980, 650)
    tk.Label(h_win, text=f"केैस हिस्ट्री: {party_name}", font=("Arial", 18, "bold"), fg="#00264d", pady=10).pack(fill="x")
    f = ttk.Frame(h_win, padding=10); f.pack(fill="x", padx=15, pady=10)
    tk.Label(f, text="तारीख:", font=("Arial", 12, "bold")).grid(row=0, column=0, padx=5, sticky="w")
    e_date = tk.Entry(f, font=("Arial", 13), width=15); e_date.grid(row=0, column=1, padx=5, sticky="w")
    e_date.insert(0, datetime.now().strftime("%d-%m-%Y"))
    tk.Button(f, text="📅", font=("Arial", 11, "bold"), bg="#e1e1e1", command=lambda: pick_date(e_date)).grid(row=0, column=2, padx=2)
    
    tk.Label(f, text="कार्यवाही:", font=("Arial", 12, "bold")).grid(row=0, column=3, padx=10, sticky="w")
    e_act = tk.Entry(f, font=("Arial", 13), width=45); e_act.grid(row=0, column=4, padx=5, sticky="ew")
    enable_hindi_typing(e_act); f.columnconfigure(4, weight=1)
    
    def add_h():
        action_text = e_act.get().strip()
        if action_text:
            c = get_db(); cur = c.cursor()
            cur.execute("INSERT INTO history (case_id, h_date, action) VALUES (?,?,?)", (case_id, e_date.get().strip(), action_text))
            cur.execute("UPDATE cases SET remark=? WHERE id=?", (action_text, case_id))
            c.commit(); c.close(); e_act.delete(0, tk.END); refresh_h()
    tk.Button(f, text="➕ जोड़ें", command=add_h, bg="green", fg="white", font=("Arial", 11, "bold"), padx=15).grid(row=0, column=5, padx=10)
    
    tree_frame = tk.Frame(h_win); tree_frame.pack(fill="both", expand=True, padx=15, pady=10)
    style = ttk.Style(); style.configure("History.Treeview", font=("Arial", 12), rowheight=40)
    v_scroll = ttk.Scrollbar(tree_frame, orient="vertical"); h_scroll = ttk.Scrollbar(tree_frame, orient="horizontal")
    h_tree = ttk.Treeview(tree_frame, columns=("ID", "Date", "Action", "Del"), show="headings", style="History.Treeview", yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
    v_scroll.config(command=h_tree.yview); h_scroll.config(command=h_tree.xview)
    
    h_tree.heading("ID", text="ID"); h_tree.heading("Date", text="पेशी की तारीख"); h_tree.heading("Action", text="उस दिन हुई कार्रवाई"); h_tree.heading("Del", text="हटाएं")
    h_tree.column("ID", width=0, minwidth=0, stretch=tk.NO); h_tree.column("Date", width=250, anchor="center"); h_tree.column("Action", width=550, anchor="w"); h_tree.column("Del", width=90, anchor="center")
    v_scroll.pack(side="right", fill="y"); h_scroll.pack(side="bottom", fill="x"); h_tree.pack(side="left", fill="both", expand=True)
    
    def on_history_click(event):
        if h_tree.identify("region", event.x, event.y) == "cell" and h_tree.identify_column(event.x) == "#4":
            vals = h_tree.item(h_tree.identify_row(event.y), "values")
            if custom_askyesno("Delete History", f"क्या आप तिथि {vals[1]} की हिस्ट्री डिलीट跨करना चाहते हैं?"):
                c = get_db(); cur = c.cursor(); cur.execute("DELETE FROM history WHERE id=?", (vals[0],)); c.commit()
                remain = cur.execute("SELECT action FROM history WHERE case_id=? ORDER BY id DESC LIMIT 1", (case_id,)).fetchone()
                cur.execute("UPDATE cases SET remark=? WHERE id=?", (remain[0] if remain else "", case_id)); c.commit(); c.close(); refresh_h()
    h_tree.bind("<Button-1>", on_history_click)

    def refresh_h():
        for i in h_tree.get_children(): h_tree.delete(i)
        c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT id, h_date, action FROM history WHERE case_id=? ORDER BY id DESC", (case_id,)).fetchall(); c.close()
        for r in rows: h_tree.insert("", "end", values=(r[0], r[1], r[2], "❌"))
    refresh_h()

def delete_case(case_id):
    if custom_askyesno("Confirm", "क्या आप वाकई इस प्रकरण को डिलीट करना चाहते हैं?"):
        c = get_db(); cur = c.cursor(); cur.execute("DELETE FROM cases WHERE id=?", (case_id,)); c.commit(); c.close(); view_diary()

def mark_decided(case_id):
    if custom_askyesno("Confirm", "क्या यह Case निर्णीत (Decided) हो गया है?"):
        c = get_db(); cur = c.cursor(); cur.execute("UPDATE cases SET status='Decided' WHERE id=?", (case_id,)); c.commit(); c.close(); view_diary()

# ─── ⚖️ [EDIT/UPDATE CASE FORM] ───
def edit_case_form(case_id, parent_win):
    conn = get_db(); cur = conn.cursor(); case_row = cur.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone(); conn.close()
    if not case_row: return
    
    edit_win = tk.Toplevel(root); edit_win.title("केस अपडेट करें"); center_window(edit_win, 620, 680) 
    tk.Label(edit_win, text="📝 : केस की जानकारी अपडेट करें", font=("Arial", 14, "bold"), fg="#007bff", pady=5).pack()
    
    fields = [("फ़ाइल संख्या", 1), ("केस नं.", 2), ("न्यायालय", 3), ("पक्षकार", 4), ("मोबाइल", 5), ("विपक्षी वकील", 6), ("पिछली तिथि", 7), ("अगली तिथि", 8), ("कार्यवाही", 11), ("कुल फीस", 9), ("जमा फीस (Paid)", 10)]
    db_cols = ["file_no", "case_no", "court", "party", "party_mob", "adv", "prev", "next", "remark", "fees", "fees_paid"]
    ents = {}
    for lbl, idx in fields:
        f = tk.Frame(edit_win); f.pack(fill="x", padx=40, pady=2)
        tk.Label(f, text=lbl, font=("Arial", 11, "bold"), width=15, anchor="w").pack(side="left")
        if db_cols[fields.index((lbl, idx))] in ['prev', 'next']:
            e = tk.Entry(f, font=("Arial", 12), relief="solid", bg="#fffdf0"); e.pack(side="left", expand=True, fill="x")
            if case_row[idx] is not None: e.insert(0, str(case_row[idx]))
            tk.Button(f, text="📅 कैलेंडर", font=("Arial", 10, "bold"), bg="#e1e1e1", command=lambda ent=e: pick_date(ent)).pack(side="right", padx=5)
        else:
            e = tk.Entry(f, font=("Arial", 12), relief="solid"); e.pack(side="left", expand=True, fill="x")
            if case_row[idx] is not None: e.insert(0, str(case_row[idx]))
            if db_cols[fields.index((lbl, idx))] in ['court', 'party', 'adv', 'remark', 'case_no']: enable_hindi_typing(e)
        ents[db_cols[fields.index((lbl, idx))]] = e

    f_wa = tk.Frame(edit_win); f_wa.pack(fill="x", padx=40, pady=4)
    tk.Label(f_wa, text="💬 व्हाट्सएप नोट:", font=("Arial", 11, "bold"), fg="#25D366", width=15, anchor="w").pack(side="left")
    wa_note_ent = tk.Entry(f_wa, font=("Arial", 12), relief="solid", fg="red"); wa_note_ent.pack(side="right", expand=True, fill="x"); enable_hindi_typing(wa_note_ent)
        
    def save_update():
        mob_num = ents["party_mob"].get().strip(); next_dt = ents["next"].get().strip(); party_name = ents["party"].get().strip(); custom_msg = wa_note_ent.get().strip(); action_text = ents["remark"].get().strip()
        data = [ents[col].get().strip() for col in db_cols]; data.append(case_id)
        c = get_db(); cur = c.cursor(); cur.execute("UPDATE cases SET file_no=?, case_no=?, court=?, party=?, party_mob=?, adv=?, prev=?, next=?, remark=?, fees=?, fees_paid=? WHERE id=?", data)
        if action_text and action_text != str(case_row[11]):
            cur.execute("INSERT INTO history (case_id, h_date, action) VALUES (?,?,?)", (case_id, datetime.now().strftime("%d-%m-%Y"), action_text))
        c.commit(); c.close(); edit_win.destroy()
        try: parent_win.destroy()
        except: pass
        if mob_num and next_dt and custom_askyesno("व्हाट्सएप सूचना", f"क्या पक्षकार {party_name} को व्हाट्सएप भेजना है?"): send_whatsapp_notice(mob_num, next_dt, party_name, custom_msg)
        custom_showinfo("सफलता", "केस सफलतापूर्वक अपडेट हो गया है!"); view_diary()
        
    tk.Button(edit_win, text="💾 अपडेट सुरक्षित करें", command=save_update, bg="#007bff", fg="white", font=("Arial", 12, "bold"), width=20, pady=4).pack(pady=10)

# ─── ⚖️ [DISPLAY DIARY GRID] ───
def display_diary_window(data_rows, title="डायरी"):
    if not data_rows:
        m_win = tk.Toplevel(root); m_win.title("सूचना"); center_window(m_win, 650, 250)
        tk.Label(m_win, text="आज कोई पेशी नहीं है" if "पेशी" in title else "इस लिस्ट में कोई Case नहीं है", font=("Arial", 26, "bold"), fg="#dc3545", pady=40).pack()
        tk.Button(m_win, text="OK", font=("Arial", 14, "bold"), width=12, command=m_win.destroy, bg="#007bff", fg="white").pack(pady=10)
        return
        
    v_win = tk.Toplevel(root); v_win.title(title); v_win.state('zoomed')
    top_bar = tk.Frame(v_win, bg="#f8f9fa", pady=5); top_bar.pack(fill="x")
    tk.Label(top_bar, text=title + " (डबल-क्लिक करके केस एडिट करें)", font=("Arial", 13, "bold"), fg="#222").pack(side="left", padx=20)
    tk.Button(top_bar, text="🖨️ प्रिंट (Excel)", bg="#17a2b8", fg="white", font=("Arial", 11, "bold"), command=lambda: print_list(data_rows, title)).pack(side="right", padx=20)
    
    container = tk.Frame(v_win); container.pack(fill="both", expand=True)
    canvas = tk.Canvas(container, bg="#f0f0f0")
    h_scroll = ttk.Scrollbar(container, orient="horizontal", command=canvas.xview); v_scroll = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
    inner_frame = tk.Frame(canvas, bg="white"); canvas.create_window((0, 0), window=inner_frame, anchor="nw")
    canvas.configure(xscrollcommand=h_scroll.set, yscrollcommand=v_scroll.set); h_scroll.pack(side="bottom", fill="x"); v_scroll.pack(side="right", fill="y"); canvas.pack(side="left", fill="both", expand=True)
    
    heads = ["क्रम सं०", "फ़ाइल सं०", "केस नं.", "न्यायालय", "पक्षकार", "मोबाइल", "विपक्षी वकील", "पिछली तिथि", "अगली तिथि", "कार्यवाही", "कुल फीस", "जमा फीस", "Doc", "History", "Status", "Del"]
    widths = [10, 12, 16, 20, 28, 14, 18, 12, 12, 22, 10, 10, 6, 10, 12, 6]
    for j, h in enumerate(heads):
        tk.Label(inner_frame, text=h, font=("Arial", 12, "bold"), bg="#333", fg="white", width=widths[j], relief="solid", height=2).grid(row=0, column=j, sticky="nsew")
        
    for i, r in enumerate(data_rows, 1):
        case_data = [str(i), str(r[1]), str(r[2]), str(r[3]), str(r[4]), str(r[5]), str(r[6]), str(r[7]), str(r[8]), str(r[11] or ""), str(r[9] or ""), str(r[10] or "")]
        for j, val in enumerate(case_data):
            lbl = tk.Label(inner_frame, text=f" {val}" if j in [2,3,4,6,9] else val, font=("Arial", 12), bg="white", width=widths[j], relief="solid", pady=12, anchor="w" if j in [2,3,4,6,9] else "center")
            lbl.grid(row=i, column=j, sticky="nsew")
            lbl.bind("<Double-1>", lambda event, cid=r[0]: edit_case_form(cid, v_win))
            
        tk.Button(inner_frame, text="📄", bg="cyan", command=lambda cid=r[0], cp=r[12]: handle_document(cid, cp)).grid(row=i, column=12, sticky="nsew")
        tk.Button(inner_frame, text="📜 History", bg="yellow", command=lambda cid=r[0], pn=r[4]: open_history(cid, pn)).grid(row=i, column=13, sticky="nsew")
        if r[13] == 'Pending':
            tk.Button(inner_frame, text="Mark Decided", bg="lightgreen", command=lambda cid=r[0]: [v_win.destroy(), mark_decided(cid)]).grid(row=i, column=14, sticky="nsew")
        else:
            tk.Label(inner_frame, text="DECIDED", bg="gray", fg="white", font=("Arial", 11)).grid(row=i, column=14, sticky="nsew")
        tk.Button(inner_frame, text="🗑", bg="#ff4d4d", fg="white", command=lambda cid=r[0]: [v_win.destroy(), delete_case(cid)]).grid(row=i, column=15, sticky="nsew")
    inner_frame.update_idletasks(); canvas.config(scrollregion=canvas.bbox("all"))

def view_diary():
    c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT * FROM cases WHERE status='Pending' ORDER BY id ASC").fetchall(); c.close(); display_diary_window(rows, "चालू प्रकरण डायरी")

def view_decided_cases():
    c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT * FROM cases WHERE status='Decided' ORDER BY id ASC").fetchall(); c.close()
    display_diary_window(rows, "निर्णीत प्रकरण की सूची")

def view_cause_list():
    today_dash = datetime.now().strftime("%d-%m-%Y"); today_slash = datetime.now().strftime("%d/%m/%Y"); today_short = datetime.now().strftime("%d-%m-%y")
    c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT * FROM cases WHERE status='Pending' AND (REPLACE(TRIM(next), '/', '-') = ? OR REPLACE(TRIM(next), '/', '-') = ? OR REPLACE(TRIM(next), '/', '-') = ?)", (today_dash, today_slash, today_short)).fetchall(); c.close()
    display_diary_window(rows, f"आज की पेशी - {today_dash}")

# ─── 📜 [ADD CASE FORM] ───
def add_case_form():
    add_win = tk.Toplevel(root); add_win.title("नया... केस दर्ज करें"); center_window(add_win, 620, 680) 
    tk.Label(add_win, text="➕ नया... केस दर्ज करें", font=("Arial", 15, "bold"), fg="#28a745", pady=5).pack()
    fields = [("फ़ाइल संख्या", 'file_no'), ("केस नं.", 'case_no'), ("न्यायालय", 'court'), ("पक्षकार", 'party'), ("मोबाइल", 'party_mob'), ("विपक्षी वकील", 'adv'), ("पिछली तिथि", 'prev'), ("अगली तिथि", 'next'), ("कार्यवाही", 'remark'), ("कुल FEES", 'fees'), ("जमा FEES (Paid)", 'fees_paid')]
    ents = {}; conn = get_db(); cur = conn.cursor(); next_f = f"{len(cur.execute('SELECT id FROM cases').fetchall())+1:02d}"; conn.close()
    for lbl, col in fields:
        f = tk.Frame(add_win); f.pack(fill="x", padx=40, pady=2) 
        tk.Label(f, text=lbl, font=("Arial", 11, "bold"), width=15, anchor="w").pack(side="left")
        if col in ['prev', 'next']:
            e = tk.Entry(f, font=("Arial", 12), relief="solid", bg="#fffdf0"); e.pack(side="left", expand=True, fill="x")
            tk.Button(f, text="📅 कैलेंडर", font=("Arial", 10, "bold"), bg="#e1e1e1", command=lambda ent=e: pick_date(ent)).pack(side="right", padx=5)
        else:
            e = tk.Entry(f, font=("Arial", 12), relief="solid"); e.pack(side="left", expand=True, fill="x")
            if col == 'file_no': e.insert(0, next_f)
            if col in ['court', 'party', 'adv', 'remark', 'case_no']: enable_hindi_typing(e)
        ents[col] = e

    f_wa = tk.Frame(add_win); f_wa.pack(fill="x", padx=40, pady=4)
    tk.Label(f_wa, text="💬 व्हाट्सएप नोट:", font=("Arial", 11, "bold"), fg="#25D366", width=15, anchor="w").pack(side="left")
    wa_note_ent = tk.Entry(f_wa, font=("Arial", 12), relief="solid", fg="red"); wa_note_ent.pack(side="right", expand=True, fill="x"); enable_hindi_typing(wa_note_ent)

    def save():
        mob_num = ents["party_mob"].get().strip(); next_dt = ents["next"].get().strip(); party_name = ents["party"].get().strip(); custom_msg = wa_note_ent.get().strip(); action_text = ents["remark"].get().strip()
        data = [ents[f[1]].get().strip() for f in fields]; data.append('Pending') 
        c = get_db(); cur = c.cursor(); cur.execute("INSERT INTO cases (file_no, case_no, court, party, party_mob, adv, prev, next, remark, fees, fees_paid, status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)", data)
        if action_text: cur.execute("INSERT INTO history (case_id, h_date, action) VALUES (?,?,?)", (cur.lastrowid, datetime.now().strftime("%d-%m-%Y"), action_text))
        c.commit(); c.close(); add_win.destroy()
        
        if mob_num and next_dt and custom_askyesno("व्हाट्सएप सूचना", f"क्या पक्षकार {party_name} को व्हाट्सएप भेजना है?"): 
            send_whatsapp_notice(mob_num, next_dt, party_name, custom_msg)
            
        custom_showinfo("सफलता", "नया... केस सफलतापूर्वक सुरक्षित कर लिया गया है!")
    tk.Button(add_win, text="💾 सुरक्षित करें", command=save, bg="#28a745", fg="white", font=("Arial", 12, "bold"), width=20, pady=4).pack(pady=10)

def profile_setup():
    p_win = tk.Toplevel(root); center_window(p_win, 500, 320); p_win.title("प्रोफ़ाइल सेटअप")
    tk.Label(p_win, text="🔧 एडवोकेट प्रोफ़ाइल", font=("Arial", 15, "bold"), pady=10).pack()
    fields = [("नाम:", 1), ("मोबाइल:", 2), ("पता:", 3)]; ents = []
    conn = get_db(); cur = conn.cursor(); old = cur.execute("SELECT * FROM profile WHERE id=1").fetchone(); conn.close()
    for lbl_text, idx in fields:
        f = tk.Frame(p_win); f.pack(fill="x", padx=30, pady=6)
        tk.Label(f, text=lbl_text, font=("Arial", 12, "bold"), width=12, anchor="w").pack(side="left")
        e = tk.Entry(f, font=("Arial", 13), relief="solid"); e.pack(side="left", expand=True, fill="x")
        if old and old[idx] is not None: e.insert(0, str(old[idx]))
        ents.append(e)
    def save():
        c = get_db(); cur = c.cursor(); cur.execute("REPLACE INTO profile (id,name,mobile,address) VALUES (1,?,?,?)", (ents[0].get(),ents[1].get(),ents[2].get())); c.commit(); c.close(); refresh_header(); p_win.destroy()
    tk.Button(p_win, text="💾 सुरक्षित करें", bg="#28a745", fg="white", font=("Arial", 12, "bold"), command=save, pady=4, width=15).pack(pady=15)

def refresh_header():
    conn = get_db(); cur = conn.cursor(); p = cur.execute("SELECT * FROM profile WHERE id=1").fetchone(); conn.close()
    if p:
        name_lbl.config(text=str(p[1]).upper(), font=("Arial", 32, "bold"))
        mob_lbl.config(text=f"मोबाइल: {p[2]}", font=("Arial", 18, "bold"))
        add_lbl.config(text=f"पता: {p[3]}", font=("Arial", 16, "bold"))

def handle_document(case_id, current_path):
    if current_path and os.path.exists(current_path): os.startfile(current_path)
    else:
        f = filedialog.askopenfilename()
        if f: 
            dest = os.path.join(DOCS_DIR, f"doc_{case_id}{os.path.splitext(f)[1]}")
            shutil.copy(f, dest); c=get_db(); cur=c.cursor(); cur.execute("UPDATE cases SET doc_path=? WHERE id=?",(dest,case_id)); c.commit(); c.close(); custom_showinfo("सफलता", "दस्तावेज़ सफलतापूर्वक अपलोड हो गया!")

# ─── 🔍 [RECORD SEARCH DASHBOARD WITH TOGGLE LIVE] ───
def open_history_and_search_dashboard():
    search_window = tk.Toplevel(root); search_window.title("केस रिकॉर्ड एवं लाइव सर्च इन्जिन"); search_window.state('zoomed')
    tk.Label(search_window, text="🔍 केस रिकॉर्ड लाइव सर्च इन्जिन", font=("Arial", 18, "bold"), fg="#00264d", pady=10).pack()
    
    f_input = tk.Frame(search_window); f_input.pack(fill="x", padx=30, pady=5)
    tk.Label(f_input, text="पक्षकार / केस नंबर / फ़ाइल सं० / न्यायालय सर्च करें:", font=("Arial", 12, "bold")).pack(anchor="w", pady=2)
    search_var = tk.StringVar()
    e_search = tk.Entry(f_input, textvariable=search_var, font=("Arial", 15), relief="solid", bg="#fffdf0"); e_search.pack(fill="x", ipady=4); e_search.focus(); enable_hindi_typing(e_search)
    
    outer_container = tk.Frame(search_window, bd=1, relief="solid"); outer_container.pack(fill="both", expand=True, padx=30, pady=15)
    canvas = tk.Canvas(outer_container, bg="#e9ecef")
    v_scroll = ttk.Scrollbar(outer_container, orient="vertical", command=canvas.yview); h_scroll = ttk.Scrollbar(outer_container, orient="horizontal", command=canvas.xview)
    grid_frame = tk.Frame(canvas, bg="#cccccc"); canvas.create_window((0, 0), window=grid_frame, anchor="nw")
    canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set); v_scroll.pack(side="right", fill="y"); h_scroll.pack(side="bottom", fill="x"); canvas.pack(side="left", fill="both", expand=True)
    
    heads = ["फ़ाइल सं०", "केस नंबर", "न्यायालय", "पक्षकार का नाम", "मोबाइल नंबर", "विपक्षी वकील", "पिछली तिथि", "अगली तिथि", "कार्यवाही"]
    widths = [12, 16, 22, 32, 16, 20, 14, 14, 28]
    
    def do_live_filter(*args):
        for widget in grid_frame.winfo_children(): widget.destroy()
        for col_idx, text in enumerate(heads):
            tk.Label(grid_frame, text=text, font=("Arial", 12, "bold"), bg="#00264d", fg="white", width=widths[col_idx], relief="solid", bd=1, height=2).grid(row=0, column=col_idx, sticky="nsew", padx=1, pady=1)
            
        term = search_var.get().strip().lower()
        c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT file_no, case_no, court, party, party_mob, adv, prev, next, remark FROM cases ORDER BY id DESC").fetchall(); c.close()
        row_idx = 1
        for r in rows:
            if not term or term in f"{r[0]} {r[1]} {r[2]} {r[3]} {r[4]} {r[5]}".lower():
                for col_idx, val in enumerate(r):
                    tk.Label(grid_frame, text=f" {val}" if col_idx in [1,2,3,5,8] else (val or ""), font=("Arial", 11), bg="white", width=widths[col_idx], relief="solid", bd=1, pady=10, anchor="w" if col_idx in [1,2,3,5,8] else "center").grid(row=row_idx, column=col_idx, sticky="nsew", padx=1, pady=1)
                row_idx += 1
        grid_frame.update_idletasks(); canvas.config(scrollregion=canvas.bbox("all"))
                
    search_var.trace_add("write", do_live_filter); do_live_filter()

# ─── ⚖️ [FEES DASHBOARD] ───
def show_fees_dashboard():
    f_win = tk.Toplevel(root); f_win.title("कार्यालय फीस वित्तीय समीक्षा"); center_window(f_win, 550, 360); f_win.grab_set()
    tk.Label(f_win, text="📈 फीस एवं रिकवरी डैशबोर्ड", font=("Arial", 18, "bold"), fg="#00264d", pady=15).pack()
    
    c = get_db(); cur = c.cursor(); rows = cur.execute("SELECT fees, fees_paid FROM cases").fetchall(); c.close()
    total_fees = 0; total_received = 0
    for r in rows:
        try: total_fees += float(r[0]) if r[0] else 0
        except: pass
        try: total_received += float(r[1]) if r[1] else 0
        except: pass
    pending_recovery = total_fees - total_received

    card_frame = tk.Frame(f_win, bg="#f8f9fa", bd=1, relief="solid", pady=10); card_frame.pack(fill="both", expand=True, padx=30, pady=10)
    
    tk.Label(card_frame, text=f"कुल निर्धारित फीस: ₹{total_fees:,.2f}", font=("Georgia", 14, "bold"), fg="#00264d", bg="#f8f9fa", pady=5).pack()
    tk.Label(card_frame, text=f"कुल जमा फीस (Received): ₹{total_received:,.2f}", font=("Georgia", 14, "bold"), fg="#28a745", bg="#f8f9fa", pady=5).pack()
    tk.Label(card_frame, text=f"कुल बकाया राशि (Recovery): ₹{pending_recovery:,.2f}", font=("Georgia", 15, "bold"), fg="#dc3545", bg="#f8f9fa", pady=8).pack()
    
    tk.Button(f_win, text="बन्द करें", font=("Arial", 11, "bold"), bg="#6c757d", fg="white", width=12, command=f_win.destroy).pack(pady=15)

# ─── 🧹 [SYSTEM CACHE CLEANER] ───
def clear_system_cache():
    user_temp = os.environ.get('TEMP', '')
    cleaned_count = 0
    if user_temp and os.path.exists(user_temp):
        for filename in os.listdir(user_temp):
            file_path = os.path.join(user_temp, filename)
            try:
                if os.path.isfile(file_path) or os.path.islink(file_path):
                    os.unlink(file_path)
                    cleaned_count += 1
                elif os.path.isdir(file_path):
                    shutil.rmtree(file_path)
                    cleaned_count += 1
            except Exception:
                pass
    custom_showinfo("सिस्टम बूस्टर", f"सॉफ्टवेयर और system ऑप्टिमाइज़ हो गए हैं!\n\nसफलतापूर्वक टेम्परेरी कैश साफ कर दिया गया है।")

# ==========================================================
# ─── 🏗️ MAIN APPLICATION ENGINE ───
# ==========================================================
if __name__ == "__main__":
    root = tk.Tk()
    root.geometry("1250x780")
    root.title("Advocate Office Software")
    root.configure(bg="#F2F2F2")

    top_frame = tk.Frame(root, bg="#00264d", height=200)
    top_frame.pack(fill="x", side="top"); top_frame.pack_propagate(False)

    logo_path = get_asset_path("logo.png")
    if os.path.exists(logo_path):
        try:
            img = Image.open(logo_path).resize((150, 150), Image.Resampling.LANCZOS)
            logo_img = ImageTk.PhotoImage(img)
            tk.Label(top_frame, image=logo_img, bg="#00264d").place(x=35, y=25)
            tk.Label(top_frame, image=logo_img, bg="#00264d").place(relx=1.0, x=-185, y=25)
        except: pass

    sub_title = tk.Label(top_frame, text="Advocate Office Software Ver. 2.0", font=("Arial", 12, "bold"), fg="lightblue", bg="#00264d"); sub_title.pack(pady=(15, 2))
    name_lbl = tk.Label(top_frame, text="", fg="gold", bg="#00264d"); name_lbl.pack(pady=2)
    mob_lbl = tk.Label(top_frame, text="मोबाइल: ", fg="#25D366", bg="#00264d"); mob_lbl.pack(pady=2)
    add_lbl = tk.Label(top_frame, text="पता: ", fg="white", bg="#00264d"); add_lbl.pack(pady=2)

    lbl_status_mode = tk.Label(root, text="⌨️ लाइव हिंदी टाइपिंग: बंद (English Mode Active) [F12 दबाएं]", font=("Arial", 12, "bold"), bg="#6c757d", fg="white", pady=6)
    lbl_status_mode.pack(fill="x")

    main_btn_frame = tk.Frame(root, bg="#F2F2F2"); main_btn_frame.pack(pady=15)
    tk.Button(main_btn_frame, text="➕ नया... केस दर्ज करें", font=("Arial", 20, "bold"), bg="#28a745", fg="white", width=24, height=2, command=add_case_form).grid(row=0, column=0, padx=25, pady=10)
    tk.Button(main_btn_frame, text="📅 आज की पेशी (Cause List)", font=("Arial", 20, "bold"), bg="#17a2b8", fg="white", width=24, height=2, command=view_cause_list).grid(row=0, column=1, padx=25, pady=10)
    tk.Button(main_btn_frame, text="📖 चालू केस डायरी देखें", font=("Arial", 20, "bold"), bg="#007bff", fg="white", width=24, height=2, command=view_diary).grid(row=1, column=0, padx=25, pady=10)
    tk.Button(main_btn_frame, text="📁 निर्णीत केस (Decided)", font=("Arial", 20, "bold"), bg="#6c757d", fg="white", width=24, height=2, command=view_decided_cases).grid(row=1, column=1, padx=25, pady=10)

    premium_btn_frame = tk.Frame(root, bg="#F2F2F2"); premium_btn_frame.pack(pady=5)
    tk.Button(premium_btn_frame, text="📈 फीस & रिकवरी डैशबोर्ड", font=("Arial", 13, "bold"), bg="#4b0082", fg="white", width=24, height=1, pady=6, command=show_fees_dashboard).grid(row=0, column=0, padx=15)
    tk.Button(premium_btn_frame, text="📋 निर्णीत प्रकरण की सूची", font=("Arial", 13, "bold"), bg="#20b2aa", fg="white", width=24, height=1, pady=6, command=view_decided_cases).grid(row=0, column=1, padx=15)
    tk.Button(premium_btn_frame, text="🧹 सिस्टम क्लीनर (Fast Engine)", font=("Arial", 13, "bold"), bg="#b22222", fg="white", width=24, height=1, pady=6, command=clear_system_cache).grid(row=0, column=2, padx=15)

    bottom_btn_frame = tk.Frame(root, bg="#F2F2F2"); bottom_btn_frame.pack(pady=15, fill="x")
    tk.Button(bottom_btn_frame, text="🗓️ पेशी कैलेंडर", font=("Arial", 14, "bold"), bg="#ff8c00", fg="white", width=18, height=2, command=open_peshi_calendar).pack(side="left", padx=(80, 10))
    btn_search = tk.Button(bottom_btn_frame, text="🔍 केस记录 सर्च engine", font=("Arial", 16, "bold"), bg="#343a40", fg="white", width=42, height=2, command=open_history_and_search_dashboard); btn_search.pack(side="left", padx=20, expand=True, fill="x")
    tk.Button(bottom_btn_frame, text="🔧 प्रोफ़ाइल सेटअप", font=("Arial", 14, "bold"), bg="#ff8c00", fg="white", width=18, height=2, command=profile_setup).pack(side="right", padx=(10, 80))

    refresh_header(); root.mainloop()