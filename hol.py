import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox, simpledialog, filedialog
import sqlite3
import shutil
import requests
from fpdf import FPDF 
import openpyxl
from datetime import datetime
import os
import qrcode
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib
import re

# --- การตั้งค่ากราฟภาษาไทย ---
matplotlib.rc('font', family='Leelawadee UI') 

# --- Configuration & Database ---
DB_NAME = 'dorm_ultimate_final.db'
BACKUP_DIR = 'backups'
LINE_TOKEN = "" 
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

DORM_NAME = "หอพัก สบายใจ"
DORM_CONTACT = "โทร: 099-999-000 | 123/4 จ.นครราชสีมา 30000"

PAYMENT_CONFIG = {
    "bank_name": "กสิกรไทย",
    "account_name": "นายโดนัล ทำ",
    "account_no": "0630758189",
    "use_promptpay": True,
    "qr_path": ""  
}

# --- Utility Functions ---
def natural_sort_key(s):
    return [int(text) if text.isdigit() else text.lower() for text in re.split('([0-9]+)', s)]

def crc16(data: str):
    crc = 0xFFFF
    for i in range(len(data)):
        crc ^= ord(data[i]) << 8
        for j in range(8):
            if crc & 0x8000: crc = (crc << 1) ^ 0x1021
            else: crc <<= 1
    return hex(crc & 0xFFFF).upper()[2:].zfill(4)

def generate_pp_payload(pp_id, amount):
    pp_id = pp_id.replace('-', '').replace(' ', '')
    id_type = "11" if len(pp_id) <= 10 else "13"
    payload = "00020101021129370016A000000677010111"
    payload += f"01{id_type}{pp_id:0>13}5802TH"
    if amount > 0:
        amt_str = f"{amount:.2f}"
        payload += f"54{len(amt_str):02}{amt_str}"
    payload += "53037646304"
    return payload + crc16(payload)

def send_line_notify(msg):
    if not LINE_TOKEN: return
    try:
        url = 'ทดสอบๆ'
        headers = {'Authorization': 'Bearer ' + LINE_TOKEN}
        requests.post(url, headers=headers, data={'message': msg})
    except: pass

class ThaiPDF(FPDF):
    def __init__(self, doc_type=""):
        super().__init__(orientation='P', unit='mm', format='A4')
        self.doc_type = doc_type
        self.set_margins(15, 15, 15)
        self.font_ready = self.add_thai_fonts()

    def add_thai_fonts(self):
        font_path = 'THSarabunNew.ttf'
        if os.path.exists(font_path):
            self.add_font('ThaiFont', '', font_path)
            self.add_font('ThaiFont', 'B', font_path)
            return True
        return False

    def header(self):
        if self.font_ready:
            self.set_fill_color(30, 41, 59)
            self.rect(0, 0, 210, 40, 'F')
            self.set_text_color(255, 255, 255)
            self.set_font('ThaiFont', 'B', 22)
            self.set_xy(15, 12)
            self.cell(100, 10, DORM_NAME, ln=0)
            
            # แสดงชื่อหัวเอกสาร
            self.set_font('ThaiFont', 'B', 24)
            self.cell(0, 10, self.doc_type, ln=1, align='R')
            
            self.set_font('ThaiFont', '', 14)
            self.set_x(15)
            self.cell(0, 8, DORM_CONTACT, ln=1)
            self.ln(15)

def init_db():
    if not os.path.exists(BACKUP_DIR): os.makedirs(BACKUP_DIR)
    with sqlite3.connect(DB_NAME) as conn:
        c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE, password TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS payments (id INTEGER PRIMARY KEY AUTOINCREMENT, amount REAL, pay_date TEXT, month_year TEXT, room_no TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS rooms (id INTEGER PRIMARY KEY, room_no TEXT UNIQUE, price REAL, status TEXT, payment_status TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS tenants (id INTEGER PRIMARY KEY, name TEXT, phone TEXT, room_id INTEGER, deposit REAL, start_date TEXT, contract_period TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS meters (room_id INTEGER PRIMARY KEY, last_elec INTEGER, last_water INTEGER, note TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)''')
        
        if c.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
            c.execute("INSERT INTO users (username, password) VALUES ('admin', '1234')")
        
        global PAYMENT_CONFIG
        for key in PAYMENT_CONFIG.keys():
            val = c.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
            if val:
                if key == "use_promptpay": PAYMENT_CONFIG[key] = val[0] == "True"
                else: PAYMENT_CONFIG[key] = val[0]
            else:
                c.execute("INSERT INTO settings (key, value) VALUES (?,?)", (key, str(PAYMENT_CONFIG[key])))
        conn.commit()

    for folder in ["receipts", "invoices", "contracts", "assets"]:
        if not os.path.exists(folder): os.makedirs(folder)

class DormApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("ระบบจัดการหอพัก อยู่สบายใจ")
        self.geometry("1280x850")
        init_db()
        self.active_menu = None
        self.menu_buttons = {}
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.show_login()

    def on_closing(self):
        try:
            ts = datetime.now().strftime("%Y%m%d_%H%M")
            shutil.copy2(DB_NAME, os.path.join(BACKUP_DIR, f"auto_backup_{ts}.db"))
        except: pass
        self.destroy()

    def clear_screen(self):
        for widget in self.winfo_children(): widget.destroy()

    def show_login(self):
        self.clear_screen()
        self.bg_frame = ctk.CTkFrame(self, fg_color="#e2e8f0")
        self.bg_frame.pack(fill="both", expand=True)
        login_card = ctk.CTkFrame(self.bg_frame, width=450, height=550, corner_radius=30, fg_color="white")
        login_card.place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(login_card, text="หอพักสบายใจ", font=("Kanit", 32, "bold")).pack(pady=(50, 40))
        self.u_ent = ctk.CTkEntry(login_card, placeholder_text="User", width=300, height=50); self.u_ent.pack(pady=10)
        self.p_ent = ctk.CTkEntry(login_card, placeholder_text="Pass", show="*", width=300, height=50); self.p_ent.pack(pady=10)
        ctk.CTkButton(login_card, text="เข้าสู่ระบบ", width=300, height=55, command=self.login_logic).pack(pady=30)

    def login_logic(self):
        u, p = self.u_ent.get(), self.p_ent.get()
        conn = sqlite3.connect(DB_NAME)
        user = conn.execute("SELECT * FROM users WHERE username=? AND password=?", (u, p)).fetchone()
        conn.close()
        if user: self.show_dashboard()
        else: messagebox.showerror("ผิดพลาด", "ข้อมูลไม่ถูกต้อง")

    def show_dashboard(self):
        self.clear_screen()
        self.sidebar = ctk.CTkFrame(self, width=260, fg_color="#0f172a", corner_radius=0)
        self.sidebar.pack(side="left", fill="y")
        
        logo_frame = ctk.CTkFrame(self.sidebar, fg_color="#1e293b", corner_radius=15)
        logo_frame.pack(pady=30, padx=20, fill="x")
        ctk.CTkLabel(logo_frame, text="เมนูหลัก", font=("Kanit", 18, "bold"), text_color="#3b82f6").pack(pady=15)

        menus = [
            ("🏠 แผนผังห้องพัก", self.render_grid),
            ("📊 สถิติรายได้", self.show_analytics),
            ("🔔 LINE Notify", self.set_line_token),
            ("🏦 ตั้งค่าบัญชี/QR", self.set_payment_info),
            ("➕ เพิ่มห้องพัก", self.show_room_settings),
            ("👤 แอดมิน", self.manage_admins), 
            ("📤 ส่งออก Excel", self.export_excel)
        ]
        
        for text, command in menus:
            btn = ctk.CTkButton(self.sidebar, text=f"  {text}", command=lambda c=command, t=text: self.menu_click(c, t),
                                fg_color="transparent", text_color="#94a3b8", anchor="w", font=("Kanit", 15), height=50)
            btn.pack(fill="x", padx=15, pady=4)
            self.menu_buttons[text] = btn

        self.main_container = ctk.CTkFrame(self, fg_color="#f8fafc", corner_radius=0)
        self.main_container.pack(side="right", fill="both", expand=True)

        header = ctk.CTkFrame(self.main_container, fg_color="white", height=80, corner_radius=0); header.pack(fill="x")
        
        self.search_ent = ctk.CTkEntry(header, placeholder_text="🔍 ค้นหาเลขห้องที่นี่...", width=400, height=45, font=("Kanit", 14))
        self.search_ent.pack(side="left", padx=30, pady=20)
        self.search_ent.bind("<KeyRelease>", lambda e: self.render_grid())
        
        ctk.CTkButton(header, text="Log out", fg_color="#ef4444", command=self.show_login).pack(side="right", padx=30)

        self.stats_frame = ctk.CTkFrame(self.main_container, fg_color="transparent"); self.stats_frame.pack(fill="x", padx=20, pady=10)
        self.main_view = ctk.CTkScrollableFrame(self.main_container, fg_color="transparent"); self.main_view.pack(fill="both", expand=True, padx=20)
        
        self.update_sidebar_summary()
        self.menu_click(self.render_grid, "🏠 แผนผังห้องพัก")

    def menu_click(self, command, text):
        for btn_text, btn_obj in self.menu_buttons.items():
            btn_obj.configure(fg_color="#3b82f6" if btn_text == text else "transparent", text_color="white" if btn_text == text else "#94a3b8")
        command()

    def update_sidebar_summary(self):
        for w in self.stats_frame.winfo_children(): w.destroy()
        conn = sqlite3.connect(DB_NAME)
        total = conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0]
        occupied = conn.execute("SELECT COUNT(*) FROM rooms WHERE status='Occupied'").fetchone()[0]
        pending = conn.execute("SELECT COUNT(*) FROM rooms WHERE payment_status='Pending'").fetchone()[0]
        conn.close()
        for title, val, color in [("ห้องทั้งหมด", total, "#3b82f6"), ("มีผู้เช่า", occupied, "#10b981"), ("ค้างชำระ", pending, "#ef4444")]:
            card = ctk.CTkFrame(self.stats_frame, fg_color="white", width=200, height=100, corner_radius=15)
            card.pack(side="left", padx=10, fill="both", expand=True)
            ctk.CTkLabel(card, text=title, font=("Kanit", 14)).pack(pady=(15,0))
            ctk.CTkLabel(card, text=str(val), font=("Kanit", 28, "bold"), text_color=color).pack()

    def render_grid(self):
        for widget in self.main_view.winfo_children(): widget.destroy()
        grid = ctk.CTkFrame(self.main_view, fg_color="transparent"); grid.pack(fill="both", expand=True)
        grid.grid_columnconfigure((0, 1, 2, 3), weight=1)
        
        q = self.search_ent.get()
        conn = sqlite3.connect(DB_NAME)
        rooms = conn.execute(f"SELECT * FROM rooms WHERE room_no LIKE ?", (f'%{q}%',)).fetchall()
        conn.close()
        rooms.sort(key=lambda x: natural_sort_key(x[1]))

        for i, (r_id, r_no, price, status, p_status) in enumerate(rooms):
            bg_card = "white"
            txt_status = "ว่าง"
            color = "#10b981" 
            
            if status == "Occupied":
                txt_status = "มีผู้พัก"
                color = "#3b82f6" 
            if status == "Maintenance":
                txt_status = "ปิดปรับปรุง"
                color = "#f59e0b" 
            if p_status == "Pending":
                txt_status = "ค้างชำระ"
                color = "#ef4444" 

            card = ctk.CTkFrame(grid, fg_color=bg_card, height=200, corner_radius=20, border_width=1, border_color="#e2e8f0")
            card.grid(row=i//4, column=i%4, padx=10, pady=10, sticky="nsew")
            card.grid_propagate(False)

            ctk.CTkLabel(card, text=f"ห้อง {r_no}", font=("Kanit", 20, "bold")).pack(pady=(15, 2))
            ctk.CTkLabel(card, text=f"{price:,.0f}.-", font=("Kanit", 14), text_color="#64748b").pack()
            
            st_lbl = ctk.CTkLabel(card, text=txt_status, font=("Kanit", 12, "bold"), text_color=color)
            st_lbl.pack(pady=2)

            btn = ctk.CTkButton(card, text="จัดการ", height=35, fg_color=color, command=lambda r=r_id, n=r_no, s=status, p=price: self.manage_room(r, n, s, p))
            btn.pack(side="bottom", pady=15, padx=20, fill="x")

    def manage_room(self, r_id, r_no, status, price):
        win = ctk.CTkToplevel(self); win.geometry("450x850"); win.title(f"ห้อง {r_no}"); win.attributes("-topmost", True)
        conn = sqlite3.connect(DB_NAME)
        m = conn.execute("SELECT last_elec, last_water, note FROM meters WHERE room_id=?", (r_id,)).fetchone()
        t = conn.execute("SELECT name, phone, deposit, contract_period FROM tenants WHERE room_id=?", (r_id,)).fetchone()
        conn.close()

        ctk.CTkLabel(win, text=f"ห้อง {r_no}", font=("Kanit", 24, "bold"), text_color="#3b82f6").pack(pady=20)
        
        price_frame = ctk.CTkFrame(win, fg_color="#eff6ff"); price_frame.pack(pady=10, padx=30, fill="x")
        ctk.CTkLabel(price_frame, text=f"ราคาค่าเช่าปัจจุบัน: {price:,.2f} บาท", font=("Kanit", 14)).pack(side="left", padx=15, pady=10)
        
        def change_price():
            new_p = simpledialog.askfloat("แก้ไขราคา", f"ระบุราคาใหม่สำหรับห้อง {r_no}:", initialvalue=price)
            if new_p:
                conn = sqlite3.connect(DB_NAME)
                conn.execute("UPDATE rooms SET price=? WHERE id=?", (new_p, r_id))
                conn.commit(); conn.close(); win.destroy(); self.render_grid()

        ctk.CTkButton(price_frame, text="แก้ไขราคา", width=80, height=30, command=change_price).pack(side="right", padx=10)

        if status == "Occupied" and t:
            info_frame = ctk.CTkFrame(win, fg_color="#f8fafc"); info_frame.pack(pady=10, padx=30, fill="x")
            ctk.CTkLabel(info_frame, text=f"👤 {t[0]} | 📞 {t[1]}", font=("Kanit", 14)).pack(pady=5)
            ctk.CTkLabel(info_frame, text=f"📄 สัญญา: {t[3] if t[3] else 'ไม่ได้ระบุ'}", font=("Kanit", 12), text_color="#64748b").pack(pady=5)
            
            ne = ctk.CTkEntry(win, placeholder_text=f"มิเตอร์ไฟ (เดิม {m[0]})", width=350, height=45); ne.pack(pady=5)
            nw = ctk.CTkEntry(win, placeholder_text=f"มิเตอร์น้ำ (เดิม {m[1]})", width=350, height=45); nw.pack(pady=5)
            note_b = ctk.CTkEntry(win, placeholder_text="หมายเหตุ", width=350, height=45); note_b.pack(pady=5)
            
            calc_lbl = ctk.CTkLabel(win, text="ยอดรวม: 0.00 บาท", font=("Kanit", 22, "bold"), text_color="#2563eb"); calc_lbl.pack(pady=15)

            def update_price():
                try:
                    total = price + (int(ne.get() or m[0])-m[0])*7 + (int(nw.get() or m[1])-m[1])*18
                    calc_lbl.configure(text=f"ยอดรวม: {total:,.2f} บาท")
                    return total
                except: return 0

            ctk.CTkButton(win, text="คำนวณ", fg_color="#64748b", command=update_price).pack(pady=5)
            
            def process_bill(is_pay):
                total = update_price()
                current_month = datetime.now().strftime("%m/%Y")
                self.gen_pdf(r_no, t[0], price, (m[0], int(ne.get() or m[0])), (m[1], int(nw.get() or m[1])), total, is_pay, note_b.get())
                
                conn = sqlite3.connect(DB_NAME)
                conn.execute("UPDATE meters SET last_elec=?, last_water=?, note=? WHERE room_id=?", (int(ne.get() or m[0]), int(nw.get() or m[1]), note_b.get(), r_id))
                conn.execute("UPDATE rooms SET payment_status=? WHERE id=?", ('Paid' if is_pay else 'Pending', r_id))
                if is_pay: conn.execute("INSERT INTO payments (amount, pay_date, month_year, room_no) VALUES (?,?,?,?)", (total, datetime.now().strftime("%Y-%m-%d"), current_month, r_no))
                conn.commit(); conn.close()
                send_line_notify(f"📌 ห้อง {r_no}: {'ชำระแล้ว' if is_pay else 'ค้างชำระ'} {total:,.2f} บ.")
                win.destroy(); self.render_grid(); self.update_sidebar_summary()

            ctk.CTkButton(win, text="ออกใบแจ้งหนี้", fg_color="#f59e0b", height=50, width=350, command=lambda: process_bill(False)).pack(pady=5)
            ctk.CTkButton(win, text="รับเงิน/ใบเสร็จ", fg_color="#10b981", height=50, width=350, command=lambda: process_bill(True)).pack(pady=5)
            ctk.CTkButton(win, text="เช็คเอาท์ (Checkout)", fg_color="#ef4444", height=45, width=350, command=lambda: self.checkout(r_id, r_no, win)).pack(pady=15)
            
        else:
            n_ent = ctk.CTkEntry(win, placeholder_text="ชื่อผู้เช่า", width=350, height=50); n_ent.pack(pady=10)
            p_ent = ctk.CTkEntry(win, placeholder_text="เบอร์โทร", width=350, height=50); p_ent.pack(pady=10)
            d_ent = ctk.CTkEntry(win, placeholder_text="เงินประกัน", width=350, height=50); d_ent.pack(pady=10)
            c_ent = ctk.CTkEntry(win, placeholder_text="ระยะเวลาสัญญา (เช่น 6 เดือน)", width=350, height=50); c_ent.pack(pady=10)
            
            def checkin():
                if not n_ent.get(): return
                conn = sqlite3.connect(DB_NAME)
                conn.execute("INSERT INTO tenants (name, phone, room_id, deposit, start_date, contract_period) VALUES (?,?,?,?,?,?)", 
                             (n_ent.get(), p_ent.get(), r_id, d_ent.get() or 0, datetime.now().strftime("%Y-%m-%d"), c_ent.get()))
                conn.execute("UPDATE rooms SET status='Occupied', payment_status='Paid' WHERE id=?", (r_id,))
                conn.commit(); conn.close(); win.destroy(); self.render_grid(); self.update_sidebar_summary()

            ctk.CTkButton(win, text="เช็คอิน (Check-in)", height=55, width=350, command=checkin).pack(pady=15)
            
            st = "Available" if status=="Maintenance" else "Maintenance"
            btn_st = "เปิดห้องว่าง" if status=="Maintenance" else "ปิดปรับปรุง"
            ctk.CTkButton(win, text=btn_st, fg_color="#334155", command=lambda: self.update_status(r_id, st, win)).pack(pady=5)

    def checkout(self, r_id, r_no, win):
        if messagebox.askyesno("ยืนยัน", f"ต้องการเช็คเอาท์ห้อง {r_no} ใช่หรือไม่?\nข้อมูลผู้เช่าเดิมจะถูกลบ"):
            conn = sqlite3.connect(DB_NAME)
            conn.execute("DELETE FROM tenants WHERE room_id=?", (r_id,))
            conn.execute("UPDATE rooms SET status='Available', payment_status='Paid' WHERE id=?", (r_id,))
            conn.commit(); conn.close()
            win.destroy(); self.render_grid(); self.update_sidebar_summary()
            messagebox.showinfo("สำเร็จ", f"ห้อง {r_no} ว่างแล้ว")

    def update_status(self, r_id, st, win):
        conn = sqlite3.connect(DB_NAME)
        conn.execute("UPDATE rooms SET status=? WHERE id=?", (st, r_id))
        conn.commit(); conn.close()
        win.destroy(); self.render_grid()

    def gen_pdf(self, rno, name, p, e_v, w_v, total, is_pay, note):
        # กำหนดชื่อหัวเอกสาร
        doc_type_text = "ใบเสร็จรับเงิน" if is_pay else "ใบแจ้งหนี้"
        
        pdf = ThaiPDF(doc_type=doc_type_text)
        pdf.add_page()
        pdf.set_font('ThaiFont', '', 14)
        date_str = datetime.now().strftime("%d/%m/%Y")
        month_str = datetime.now().strftime("%m/%Y")
        
        pdf.cell(90, 8, f"ผู้เช่า: {name}"); pdf.cell(90, 8, f"รอบเดือน: {month_str}", ln=1, align='R')
        pdf.cell(90, 8, f"ห้อง: {rno}"); pdf.cell(90, 8, f"วันที่ออกเอกสาร: {date_str}", ln=1, align='R')
        pdf.ln(5)
        
        pdf.set_fill_color(240, 240, 240)
        pdf.cell(75, 10, " รายการ", 1, 0, 'L', True)
        pdf.cell(60, 10, "เลขมิเตอร์ (เดิม - ใหม่)", 1, 0, 'C', True)
        pdf.cell(20, 10, "หน่วย", 1, 0, 'C', True)
        pdf.cell(30, 10, "จำนวนเงิน", 1, 1, 'C', True)
        
        # รายการค่าเช่า (แสดงเหมือนกันทั้งใบแจ้งหนี้และใบเสร็จ)
        pdf.cell(75, 10, " ค่าเช่าห้องพัก", 1)
        pdf.cell(60, 10, "-", 1, 0, 'C')
        pdf.cell(20, 10, "1", 1, 0, 'C')
        pdf.cell(30, 10, f"{p:,.2f}", 1, 1, 'R')
        
        # รายการค่าไฟ
        e_units = e_v[1] - e_v[0]
        pdf.cell(75, 10, " ค่าไฟฟ้า (หน่วยละ 8 บาท)", 1)
        pdf.cell(60, 10, f"{e_v[0]} - {e_v[1]}", 1, 0, 'C')
        pdf.cell(20, 10, f"{e_units}", 1, 0, 'C')
        pdf.cell(30, 10, f"{e_units*8:,.2f}", 1, 1, 'R')
        
        # รายการค่าน้ำ
        w_units = w_v[1] - w_v[0]
        pdf.cell(75, 10, " ค่าน้ำประปา (หน่วยละ 20 บาท)", 1)
        pdf.cell(60, 10, f"{w_v[0]} - {w_v[1]}", 1, 0, 'C')
        pdf.cell(20, 10, f"{w_units}", 1, 0, 'C')
        pdf.cell(30, 10, f"{w_units*20:,.2f}", 1, 1, 'R')
        
        pdf.set_fill_color(30, 41, 59); pdf.set_text_color(255, 255, 255)
        pdf.cell(155, 12, " ยอดรวมสุทธิที่ต้องชำระ ", 1, 0, 'R', True)
        pdf.cell(30, 12, f"{total:,.2f} ", 1, 1, 'R', True)
        
        pdf.ln(10); pdf.set_text_color(0, 0, 0); pdf.set_font('ThaiFont', 'B', 14)
        
        # ส่วนแสดงหมายเหตุพิเศษ (สีแดง) เฉพาะใบแจ้งหนี้
        if not is_pay:
            pdf.set_text_color(200, 0, 0)  # สีแดง
            pdf.cell(0, 8, "หมายเหตุ: กรุณาชำระไม่เกินวันที่ 10 ของเดือน ถ้าเกินปรับวันละ 100 บาท", ln=1)
            pdf.set_text_color(0, 0, 0)    # กลับเป็นสีดำ
            pdf.ln(2)

        pdf.cell(0, 8, "ข้อมูลการชำระเงิน:", ln=1)
        pdf.set_font('ThaiFont', '', 12)
        
        curr_y = pdf.get_y()
        pdf.cell(0, 6, f"ธนาคาร: {PAYMENT_CONFIG['bank_name']}", ln=1)
        pdf.cell(0, 6, f"ชื่อบัญชี: {PAYMENT_CONFIG['account_name']}", ln=1)
        pdf.cell(0, 6, f"เลขบัญชี: {PAYMENT_CONFIG['account_no']}", ln=1)
        if note: pdf.cell(0, 10, f"หมายเหตุเพิ่มเติม: {note}", ln=1)

        # แสดง QR Code เฉพาะใบแจ้งหนี้
        if not is_pay:
            qr_file = ""
            if PAYMENT_CONFIG['qr_path'] and os.path.exists(PAYMENT_CONFIG['qr_path']):
                qr_file = PAYMENT_CONFIG['qr_path']
            elif PAYMENT_CONFIG['use_promptpay']:
                qr = qrcode.make(generate_pp_payload(PAYMENT_CONFIG['account_no'], total))
                qr.save("temp_qr.png")
                qr_file = "temp_qr.png"
            
            if qr_file:
                pdf.image(qr_file, x=145, y=curr_y - 2, w=35)
        
        save_folder = 'receipts' if is_pay else 'invoices'
        pdf.output(f"{save_folder}/Bill_{rno}.pdf")
        os.startfile(os.path.abspath(save_folder))

    def set_payment_info(self):
        win = ctk.CTkToplevel(self); win.geometry("450x650"); win.title("ตั้งค่าบัญชีรับเงิน")
        win.attributes("-topmost", True)
        ctk.CTkLabel(win, text="ตั้งค่าบัญชีรับเงิน & QR", font=("Kanit", 20, "bold")).pack(pady=20)
        bank_ent = ctk.CTkEntry(win, placeholder_text="ธนาคาร", width=300, height=45); bank_ent.pack(pady=10)
        bank_ent.insert(0, PAYMENT_CONFIG['bank_name'])
        name_ent = ctk.CTkEntry(win, placeholder_text="ชื่อบัญชี", width=300, height=45); name_ent.pack(pady=10)
        name_ent.insert(0, PAYMENT_CONFIG['account_name'])
        no_ent = ctk.CTkEntry(win, placeholder_text="เลขบัญชี / เบอร์ PromptPay", width=300, height=45); no_ent.pack(pady=10)
        no_ent.insert(0, PAYMENT_CONFIG['account_no'])
        qr_path_var = ctk.StringVar(value=PAYMENT_CONFIG['qr_path'])
        
        def select_qr():
            path = filedialog.askopenfilename(filetypes=[("Image files", "*.png *.jpg *.jpeg")])
            if path:
                ext = os.path.splitext(path)[1]
                new_path = f"assets/admin_qr{ext}"
                shutil.copy2(path, new_path)
                qr_path_var.set(new_path)
                lbl_path.configure(text=f"ไฟล์: {os.path.basename(new_path)}")

        ctk.CTkButton(win, text="เลือกรูป QR Code (แอดมินอัปโหลดเอง)", fg_color="#64748b", command=select_qr).pack(pady=10)
        lbl_path = ctk.CTkLabel(win, text=f"ไฟล์ปัจจุบัน: {os.path.basename(qr_path_var.get()) if qr_path_var.get() else 'ไม่มี'}", font=("Kanit", 10))
        lbl_path.pack()
        use_pp_var = ctk.BooleanVar(value=PAYMENT_CONFIG['use_promptpay'])
        ctk.CTkCheckBox(win, text="ใช้ระบบเจน QR อัตโนมัติ", variable=use_pp_var).pack(pady=20)
        
        def save():
            global PAYMENT_CONFIG
            PAYMENT_CONFIG = {"bank_name": bank_ent.get(), "account_name": name_ent.get(), "account_no": no_ent.get(), "use_promptpay": use_pp_var.get(), "qr_path": qr_path_var.get()}
            conn = sqlite3.connect(DB_NAME)
            for k, v in PAYMENT_CONFIG.items(): conn.execute("UPDATE settings SET value=? WHERE key=?", (str(v), k))
            conn.commit(); conn.close(); win.destroy()
            messagebox.showinfo("สำเร็จ", "บันทึกข้อมูลเรียบร้อยแล้ว")
        ctk.CTkButton(win, text="บันทึกข้อมูลทั้งหมด", width=300, height=50, command=save).pack(pady=20)

    def show_analytics(self):
        for w in self.main_view.winfo_children(): w.destroy()
        conn = sqlite3.connect(DB_NAME); data = conn.execute("SELECT month_year, SUM(amount) FROM payments GROUP BY month_year ORDER BY id DESC LIMIT 6").fetchall(); conn.close()
        if not data: return
        months, sums = [x[0] for x in reversed(data)], [x[1] for x in reversed(data)]
        fig, ax = plt.subplots(figsize=(8, 4)); ax.plot(months, sums, marker='o', color='#3b82f6'); ax.set_title("รายได้ย้อนหลัง")
        FigureCanvasTkAgg(fig, master=self.main_view).get_tk_widget().pack(pady=20, fill="both")

    def set_line_token(self):
        global LINE_TOKEN; res = simpledialog.askstring("LINE", "Token:", initialvalue=LINE_TOKEN)
        if res: LINE_TOKEN = res

    def manage_admins(self):
        win = ctk.CTkToplevel(self); win.geometry("650x600")
        u = ctk.CTkEntry(win, placeholder_text="User", width=250); u.pack(pady=10)
        p = ctk.CTkEntry(win, placeholder_text="Pass", show="*", width=250); p.pack(pady=10)
        def add():
            conn = sqlite3.connect(DB_NAME); conn.execute("INSERT INTO users (username, password) VALUES (?,?)", (u.get(), p.get())); conn.commit(); conn.close(); win.destroy()
        ctk.CTkButton(win, text="เพิ่มแอดมิน", command=add).pack(pady=20)

    def show_room_settings(self):
        win = ctk.CTkToplevel(self); win.geometry("650x600")
        s = ctk.CTkEntry(win, placeholder_text="เลขห้องเริ่มต้น", width=300); s.pack(pady=10)
        e = ctk.CTkEntry(win, placeholder_text="เลขห้องสุดท้าย", width=300); e.pack(pady=10)
        p = ctk.CTkEntry(win, placeholder_text="ราคามาตรฐาน", width=300); p.pack(pady=10)
        def save():
            conn = sqlite3.connect(DB_NAME)
            for i in range(int(s.get()), int(e.get())+1):
                conn.execute("INSERT OR IGNORE INTO rooms (room_no, price, status, payment_status) VALUES (?,?,'Available','Paid')", (str(i), float(p.get())))
                conn.execute("INSERT OR IGNORE INTO meters (room_id, last_elec, last_water) VALUES ((SELECT id FROM rooms WHERE room_no=?), 0, 0)", (str(i),))
            conn.commit(); conn.close(); self.render_grid(); win.destroy()
        ctk.CTkButton(win, text="สร้างห้อง", command=save).pack(pady=20)

    def export_excel(self):
        wb = openpyxl.Workbook(); ws = wb.active; ws.append(["วันที่", "ห้อง", "ยอดเงิน"])
        conn = sqlite3.connect(DB_NAME); [ws.append(r) for r in conn.execute("SELECT pay_date, room_no, amount FROM payments").fetchall()]; conn.close()
        path = f"Report_{datetime.now().strftime('%Y%m%d')}.xlsx"; wb.save(path); os.startfile(os.getcwd())

if __name__ == "__main__":
    app = DormApp(); app.mainloop()