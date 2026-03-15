import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import sqlite3
from datetime import datetime, date, timedelta
import re
import csv
import time
import webbrowser
import os
import pandas as pd

try:
    import pywhatkit
    PYWHATKIT_AVAILABLE = True
except ImportError:
    PYWHATKIT_AVAILABLE = False


def create_db():
    conn = sqlite3.connect('salon.db')
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS services
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  name TEXT UNIQUE NOT NULL,
                  price REAL NOT NULL)''')
    c.execute('''CREATE TABLE IF NOT EXISTS clients
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  name TEXT NOT NULL,
                  phone TEXT UNIQUE)''')
    c.execute('''CREATE TABLE IF NOT EXISTS staff_users
                 (id INTEGER PRIMARY KEY,
                  name TEXT,
                  password TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS transactions
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  client_id INTEGER,
                  date TEXT,
                  service_id INTEGER,
                  quantity INTEGER DEFAULT 1,
                  total_price REAL,
                  notes TEXT,
                  staff_id INTEGER,
                  payment_mode TEXT DEFAULT 'Cash',
                  FOREIGN KEY(client_id) REFERENCES clients(id),
                  FOREIGN KEY(service_id) REFERENCES services(id),
                  FOREIGN KEY(staff_id) REFERENCES staff_users(id))''')
    c.execute("INSERT OR IGNORE INTO staff_users (id, name, password) VALUES (1, 'Admin', 'admin')")
    try:
        c.execute("ALTER TABLE transactions ADD COLUMN payment_mode TEXT DEFAULT 'Cash'")
        conn.commit()
    except sqlite3.OperationalError:
        pass
    c.execute("UPDATE transactions SET payment_mode = 'Cash' WHERE payment_mode IS NULL OR payment_mode = ''")
    conn.commit()
    conn.close()


def create_backups_folder():
    os.makedirs("backups", exist_ok=True)


def get_backup_filename(d: date = None) -> str:
    if d is None:
        d = date.today()
    return f"backups/aara_transactions_{d.strftime('%Y-%m-%d')}.xlsx"


def daily_backup_already_exists(today: date = None) -> bool:
    if today is None:
        today = date.today()
    return os.path.exists(get_backup_filename(today))


def perform_daily_backup(model):
    today = date.today()
    if daily_backup_already_exists(today):
        return False, "Backup already exists for today"
    yesterday = today - timedelta(days=1)
    from_date = "2023-01-01"
    to_date = yesterday.strftime("%Y-%m-%d")
    rows = model.get_transactions_grouped(from_date, to_date)
    if not rows:
        return False, "No transactions to backup"
    data = []
    for row in rows:
        trans_id, cname, phone, vdate, services, qty, amount, notes, staff_list, payment_list = row
        data.append({
            "Visit ID": trans_id,
            "Client Name": cname,
            "Phone": phone,
            "Visit Date": vdate,
            "Services": services or "",
            "Total Qty": qty or 0,
            f"Amount ({ProfessionalSalonApp.CURRENCY})": round(amount, 3),
            "Notes": (notes or "").strip(),
            "Staff": staff_list or "Unknown",
            "Payment Modes": payment_list or "Cash"
        })
    df = pd.DataFrame(data)
    try:
        with pd.ExcelWriter(get_backup_filename(today), engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name="Transactions", index=False)
            ws = writer.sheets["Transactions"]
            for column_cells in ws.columns:
                length = max(len(str(cell.value or "")) for cell in column_cells)
                ws.column_dimensions[column_cells[0].column_letter].width = min(length + 2, 60)
        return True, f"Backup created: {get_backup_filename(today)} ({len(rows)} visits)"
    except Exception as e:
        return False, f"Backup failed: {str(e)}"


class SalonModel:
    def __init__(self):
        self.conn = sqlite3.connect('salon.db')
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute("PRAGMA foreign_keys=ON")

    def add_service(self, name, price):
        c = self.conn.cursor()
        name = name.strip()
        if not name or price <= 0:
            return False, "Invalid service name or price"
        try:
            c.execute("INSERT INTO services (name, price) VALUES (?, ?)", (name, price))
            self.conn.commit()
            return True, "Service added successfully"
        except sqlite3.IntegrityError:
            return False, "Service name already exists"

    def update_service(self, service_id, name, price):
        c = self.conn.cursor()
        name = name.strip()
        if not name or price <= 0:
            return False, "Invalid service name or price"
        try:
            c.execute("UPDATE services SET name=?, price=? WHERE id=?", (name, price, service_id))
            if c.rowcount == 0:
                return False, "Service not found"
            self.conn.commit()
            return True, "Service updated successfully"
        except sqlite3.IntegrityError:
            return False, "Service name already exists"

    def delete_service(self, service_id):
        c = self.conn.cursor()
        c.execute("SELECT COUNT(*) FROM transactions WHERE service_id=?", (service_id,))
        count = c.fetchone()[0]
        if count > 0:
            return False, f"Cannot delete: used in {count} transaction(s)"
        try:
            c.execute("DELETE FROM services WHERE id=?", (service_id,))
            self.conn.commit()
            return True, "Service deleted"
        except Exception as e:
            return False, str(e)

    def get_all_services(self):
        c = self.conn.cursor()
        c.execute("SELECT name, price, id FROM services ORDER BY name")
        return c.fetchall()

    def add_client(self, name, phone):
        c = self.conn.cursor()
        name = " ".join(name.strip().split())
        phone = str(phone).strip()
        try:
            c.execute("INSERT INTO clients (name, phone) VALUES (?,?)", (name, phone))
            self.conn.commit()
            return c.lastrowid
        except sqlite3.IntegrityError:
            c.execute("SELECT id FROM clients WHERE phone=?", (phone,))
            return c.fetchone()[0]

    def get_client_by_phone(self, phone):
        c = self.conn.cursor()
        phone = str(phone).strip()
        c.execute("SELECT id, name, phone FROM clients WHERE phone = ?", (phone,))
        row = c.fetchone()
        if row:
            return row
        return None

    def get_or_create_staff(self, name):
        c = self.conn.cursor()
        name = name.strip()
        c.execute("SELECT id FROM staff_users WHERE name=?", (name,))
        row = c.fetchone()
        if row:
            return row[0]
        c.execute("INSERT INTO staff_users (name, password) VALUES (?, 'auto')", (name,))
        self.conn.commit()
        return c.lastrowid

    def add_transaction(self, client_id, date, service_id, qty, total, notes, staff_id=1, payment_mode='Cash'):
        c = self.conn.cursor()
        if not payment_mode or str(payment_mode).strip() == '':
            payment_mode = 'Cash'
        c.execute("""INSERT INTO transactions
                     (client_id, date, service_id, quantity, total_price, notes, staff_id, payment_mode)
                     VALUES (?,?,?,?,?,?,?,?)""",
                  (client_id, date, service_id, qty, total, notes.strip() or None, staff_id, payment_mode))
        self.conn.commit()

    def get_transactions_grouped(self, from_date, to_date, phone_filter="", name_filter="", staff_filter="", payment_filter=""):
        c = self.conn.cursor()
        clean_phone_filter = ""
        if phone_filter:
            clean_phone_filter = re.sub(r'[^0-9]', '', str(phone_filter).strip())

        query = """
            SELECT
                MIN(t.id) AS trans_id,
                c.name,
                c.phone,
                DATE(t.date) AS visit_date,
                GROUP_CONCAT(DISTINCT s.name) AS services,
                SUM(t.quantity) AS total_qty,
                SUM(t.total_price) AS grand_total,
                GROUP_CONCAT(DISTINCT CASE WHEN t.notes IS NOT NULL THEN t.notes END) AS all_notes,
                GROUP_CONCAT(DISTINCT COALESCE(st.name, 'Unknown')) AS staff_list,
                GROUP_CONCAT(DISTINCT COALESCE(t.payment_mode, 'Cash')) AS payment_modes
            FROM transactions t
            JOIN clients c ON t.client_id = c.id
            JOIN services s ON t.service_id = s.id
            LEFT JOIN staff_users st ON t.staff_id = st.id
            WHERE DATE(t.date) BETWEEN ? AND ?
        """
        params = [from_date, to_date]

        if clean_phone_filter:
            query += " AND REPLACE(REPLACE(c.phone, '+', ''), ' ', '') LIKE ?"
            params.append(f"%{clean_phone_filter}%")
        if name_filter:
            query += " AND LOWER(c.name) LIKE ?"
            params.append(f"%{name_filter.lower()}%")
        if staff_filter:
            query += " AND LOWER(st.name) LIKE ?"
            params.append(f"%{staff_filter.lower()}%")
        if payment_filter and payment_filter != "All":
            query += " AND COALESCE(t.payment_mode, 'Cash') = ?"
            params.append(payment_filter)

        query += """
            GROUP BY c.id, DATE(t.date)
            ORDER BY MAX(t.date) DESC
        """

        c.execute(query, params)
        rows = c.fetchall()

        processed_rows = []
        for row in rows:
            services = (row[4] or "").replace(",", ", ")
            notes    = (row[7] or "").replace(",", ", ")
            staff    = (row[8] or "").replace(",", ", ")
            payments = (row[9] or "").replace(",", ", ")
            processed_rows.append((
                row[0], row[1], row[2], row[3],
                services, row[5], row[6],
                notes, staff, payments
            ))
        return processed_rows

    def get_transactions(self, from_date, to_date, phone_filter="", name_filter="", staff_filter="", payment_filter=""):
        c = self.conn.cursor()
        clean_phone_filter = ""
        if phone_filter:
            clean_phone_filter = re.sub(r'[^0-9]', '', str(phone_filter).strip())

        query = """
            SELECT t.id, c.name, c.phone, t.date, s.name, t.quantity, t.total_price, t.notes,
                   COALESCE(st.name, 'Unknown') AS staff_name,
                   COALESCE(t.payment_mode, 'Cash') AS payment_mode
            FROM transactions t
            JOIN clients c ON t.client_id = c.id
            JOIN services s ON t.service_id = s.id
            LEFT JOIN staff_users st ON t.staff_id = st.id
            WHERE DATE(t.date) BETWEEN ? AND ?
        """
        params = [from_date, to_date]

        if clean_phone_filter:
            query += " AND REPLACE(REPLACE(c.phone, '+', ''), ' ', '') LIKE ?"
            params.append(f"%{clean_phone_filter}%")
        if name_filter:
            query += " AND LOWER(c.name) LIKE ?"
            params.append(f"%{name_filter.lower()}%")
        if staff_filter:
            query += " AND LOWER(st.name) LIKE ?"
            params.append(f"%{staff_filter.lower()}%")
        if payment_filter and payment_filter != "All":
            query += " AND COALESCE(t.payment_mode, 'Cash') = ?"
            params.append(payment_filter)

        query += " ORDER BY t.date DESC, t.id DESC"

        c.execute(query, params)
        rows = c.fetchall()
        return [(r[0], r[1], str(r[2]) if r[2] else '', r[3], r[4], r[5], r[6], r[7], r[8], r[9]) for r in rows]

    def get_clients_on_date(self, date):
        c = self.conn.cursor()
        c.execute("""SELECT DISTINCT c.id, c.name, c.phone
                     FROM transactions t JOIN clients c ON t.client_id = c.id
                     WHERE DATE(t.date) = ? ORDER BY c.name""", (date,))
        rows = c.fetchall()
        return [(r[0], r[1], str(r[2]) if r[2] else '') for r in rows]

    def check_duplicate_booking(self, client_id, date_str, service_id):
        c = self.conn.cursor()
        c.execute("SELECT COUNT(*) FROM transactions WHERE client_id=? AND DATE(date)=? AND service_id=?",
                  (client_id, date_str, service_id))
        return c.fetchone()[0] > 0

    def close(self):
        try:
            self.conn.close()
        except:
            pass


def make_sortable(tv, cols):
    def sort_col(col, reverse):
        data = [(tv.set(k, col), k) for k in tv.get_children('')]
        try:
            data.sort(key=lambda t: float(t[0].replace('OMR','').replace(',','') or 0) if t[0] else 0, reverse=reverse)
        except:
            data.sort(key=lambda t: str(t[0]).lower(), reverse=reverse)
        for idx, item in enumerate(data):
            tv.move(item[1], '', idx)
        tv.heading(col, command=lambda c=col: sort_col(c, not reverse))

    for col in cols:
        tv.heading(col, command=lambda c=col: sort_col(c, False))


class StatusBar(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bd=1, relief='sunken', **kwargs)
        self._lbl = tk.Label(self, text="Ready", anchor='w',
                             font=('Segoe UI', 9), padx=8)
        self._lbl.pack(fill='x')

    def set(self, msg, color='#2c3e50'):
        self._lbl.config(text=msg, fg=color)
        self.update_idletasks()

    def success(self, msg): self.set(f"✔ {msg}", '#27ae60')
    def error(self, msg):   self.set(f"✖ {msg}", '#c0392b')
    def info(self, msg):    self.set(f"ℹ {msg}", '#2980b9')


def send_whatsapp_stable(phone: str, message: str, attempt=1) -> tuple:
    if not PYWHATKIT_AVAILABLE:
        return False, "pywhatkit not installed"
    phone = str(phone).strip()
    if not phone.startswith('+'):
        phone = '+' + phone.lstrip('0')
    FAST_WAIT_OPEN = 18
    FAST_WAIT_SEND = 10
    FAST_CLOSE_TAB = 3
    INTER_MESSAGE_GAP = 5
    try:
        if attempt == 1:
            webbrowser.open("https://web.whatsapp.com")
            time.sleep(FAST_WAIT_OPEN)
        pywhatkit.sendwhatmsg_instantly(
            phone_no=phone,
            message=message,
            wait_time=FAST_WAIT_SEND,
            tab_close=True,
            close_time=FAST_CLOSE_TAB
        )
        time.sleep(INTER_MESSAGE_GAP)
        return True, ""
    except Exception as e:
        err = str(e)
        print(f"Attempt {attempt} failed → {phone}: {err}")
        if attempt <= 2:
            time.sleep(4)
            return send_whatsapp_stable(phone, message, attempt + 1)
        return False, err


class ProfessionalSalonApp:
    CURRENCY = "OMR"

    def __init__(self, root):
        self.root = root
        self.root.title("Aara Beauty Salon – Management")
        self.root.geometry("1350x860")
        self.root.minsize(1150, 760)
        self.root.configure(bg="#f5f6f5")

        create_backups_folder()
        self.style = ttk.Style()
        self.style.theme_use('clam')

        self.colors = {
            'primary': '#2c3e50', 'primary_dark': '#1e2a38',
            'accent': '#e67e22', 'accent_dark': '#d35400',
            'success': '#27ae60', 'danger': '#c0392b',
            'light': '#ecf0f1', 'gray': '#95a5a6',
            'dark_text': '#2c3e50',
        }

        self._configure_styles()
        self.model = SalonModel()

        success, msg = perform_daily_backup(self.model)
        if success:
            print("Startup backup:", msg)
        else:
            print("Startup backup skipped or failed:", msg)

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        self.current_edit_service_id = None
        self.service_lookup = {}
        self.all_service_names = []

        self._build_header()
        self._build_navbar()
        self._build_main_content()
        self._build_status_bar()

        self.current_tab = None
        self.show_tab("entry")

        self.last_bill_discount_amount = 0.0

    def _on_close(self):
        self.model.close()
        self.root.destroy()

    def _configure_styles(self):
        c = self.colors
        self.style.configure('.', background=c['light'], foreground=c['dark_text'], font=('Segoe UI', 10))
        self.style.configure('TLabel', background=c['light'])
        self.style.configure('Header.TLabel', font=('Segoe UI', 24, 'bold'), foreground='white')
        self.style.configure('TButton', padding=10, font=('Segoe UI', 11, 'bold'))
        self.style.configure('Accent.TButton', background=c['accent'], foreground='white')
        self.style.map('Accent.TButton', background=[('active', c['accent_dark'])])
        self.style.configure('Success.TButton', background=c['success'], foreground='white')
        self.style.map('Success.TButton', background=[('active', '#1e8449')])
        self.style.configure('Danger.TButton', background=c['danger'], foreground='white')
        self.style.map('Danger.TButton', background=[('active', '#a93226')])
        self.style.configure('Treeview', rowheight=28, font=('Segoe UI', 10))
        self.style.configure('Treeview.Heading', font=('Segoe UI', 11, 'bold'),
                             background='#34495e', foreground='white')
        self.style.map('Treeview', background=[('selected', '#3498db')], foreground=[('selected', 'white')])

    def _build_header(self):
        header = tk.Frame(self.root, bg=self.colors['primary_dark'], height=80)
        header.pack(fill='x')
        ttk.Label(header, text="AARA BEAUTY SALON", style='Header.TLabel',
                  background=self.colors['primary_dark']).pack(pady=18)

    def _build_navbar(self):
        nav = tk.Frame(self.root, bg=self.colors['primary'], height=50)
        nav.pack(fill='x')

        btn_style = {'font': ('Segoe UI', 11, 'bold'), 'foreground': 'white', 'bd': 0, 'relief': 'flat'}

        self.btn_entry = tk.Button(nav, text="New Booking", bg=self.colors['accent'],
                                   command=lambda: self.show_tab("entry"), **btn_style)
        self.btn_services = tk.Button(nav, text="Manage Services", bg=self.colors['primary'],
                                      command=lambda: self.show_tab("services"), **btn_style)
        self.btn_catalog = tk.Button(nav, text="Service Catalog", bg=self.colors['primary'],
                                     command=lambda: self.show_tab("catalog"), **btn_style)
        self.btn_search = tk.Button(nav, text="Records & Reports", bg=self.colors['primary'],
                                    command=lambda: self.show_tab("search"), **btn_style)
        self.btn_logs = tk.Button(nav, text="Transaction Log", bg=self.colors['primary'],
                                  command=lambda: self.show_tab("logs"), **btn_style)
        self.btn_reminders = tk.Button(nav, text="Reminders", bg=self.colors['primary'],
                                       command=lambda: self.show_tab("reminders"), **btn_style)

        for btn in [self.btn_entry, self.btn_services, self.btn_catalog,
                    self.btn_search, self.btn_logs, self.btn_reminders]:
            btn.pack(side='left', padx=2, pady=8)

    def _build_main_content(self):
        self.content = tk.Frame(self.root, bg=self.colors['light'])
        self.content.pack(fill='both', expand=True, padx=20, pady=15)

    def _build_status_bar(self):
        self.statusbar = StatusBar(self.root, bg=self.colors['light'])
        self.statusbar.pack(fill='x', side='bottom')

    def clear_content(self):
        try:
            self.root.unbind("<MouseWheel>")
            self.root.unbind("<Button-4>")
            self.root.unbind("<Button-5>")
        except:
            pass
        for w in self.content.winfo_children():
            w.destroy()

    def highlight_active_button(self, tab):
        for btn in [self.btn_entry, self.btn_services, self.btn_catalog,
                    self.btn_search, self.btn_logs, self.btn_reminders]:
            btn.config(bg=self.colors['primary'])
        if tab in ["entry", "services", "catalog", "search", "logs", "reminders"]:
            getattr(self, f"btn_{tab}").config(bg=self.colors['accent'])

    def show_tab(self, tab_name):
        self.clear_content()
        self.highlight_active_button(tab_name)
        self.current_tab = tab_name

        dispatch = {
            "entry": self._build_booking_tab,
            "services": self._build_services_tab,
            "catalog": self._build_catalog_tab,
            "search": self._build_reports_tab,
            "logs": self._build_logs_tab,
            "reminders": self._build_reminders_tab,
        }
        dispatch.get(tab_name, lambda: None)()

    def _make_tree(self, parent, cols, height=14, col_widths=None):
        container = ttk.Frame(parent)
        tv = ttk.Treeview(container, columns=cols, show='headings', height=height)
        vsb = ttk.Scrollbar(container, orient="vertical", command=tv.yview)
        hsb = ttk.Scrollbar(container, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        default_widths = {c: 130 for c in cols}
        if col_widths:
            default_widths.update(col_widths)

        for col in cols:
            tv.heading(col, text=col)
            tv.column(col, width=default_widths[col], anchor='w', stretch=True)

        tv.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        return container, tv

    def _build_catalog_tab(self):
        frame = ttk.Frame(self.content, padding=25)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text="All Available Services", font=('Segoe UI', 16, 'bold')).pack(pady=(0, 15))
        cols = ("Service", f"Price ({self.CURRENCY})", "ID")
        container, self.tv_catalog = self._make_tree(
            frame, cols, height=18,
            col_widths={"Service": 350, f"Price ({self.CURRENCY})": 140, "ID": 90}
        )
        container.pack(fill='both', expand=True)
        make_sortable(self.tv_catalog, cols)
        btn_f = ttk.Frame(frame)
        btn_f.pack(pady=10)
        ttk.Button(btn_f, text="Refresh", style='Accent.TButton',
                   command=self._refresh_catalog_list).pack(side='left', padx=6)
        ttk.Button(btn_f, text="Export CSV", style='Success.TButton',
                   command=lambda: self._export_csv(self.tv_catalog, cols, "services_catalog.csv")).pack(side='left', padx=6)
        self._refresh_catalog_list()

    def _refresh_catalog_list(self):
        if not hasattr(self, 'tv_catalog') or not self.tv_catalog.winfo_exists():
            return
        data = self.model.get_all_services()
        self.tv_catalog.delete(*self.tv_catalog.get_children())
        for name, price, sid in data:
            self.tv_catalog.insert("", "end", values=(name, f"{self.CURRENCY}{price:.3f}", sid))
        self.statusbar.info(f"Loaded {len(data)} services")

    def _build_services_tab(self):
        frame = ttk.Frame(self.content, padding=20)
        frame.pack(fill='both', expand=True)

        add_frame = ttk.LabelFrame(frame, text=" Add New Service ", padding=15)
        add_frame.pack(fill='x', pady=(0, 15))

        ttk.Label(add_frame, text="Service Name:").grid(row=0, column=0, sticky='w', padx=(0, 12), pady=8)
        self.ent_add_svc_name = ttk.Entry(add_frame, width=45)
        self.ent_add_svc_name.grid(row=0, column=1, sticky='w', pady=8)

        ttk.Label(add_frame, text=f"Price ({self.CURRENCY}):").grid(row=1, column=0, sticky='w', padx=(0, 12), pady=8)
        self.ent_add_price = ttk.Entry(add_frame, width=12)
        self.ent_add_price.grid(row=1, column=1, sticky='w', pady=8)

        ttk.Button(add_frame, text="SAVE NEW SERVICE", style='Accent.TButton',
                   command=self._save_new_service).grid(row=1, column=2, padx=20, pady=8, sticky='e')

        edit_frame = ttk.LabelFrame(frame, text=" Edit / Delete Service ", padding=15)
        edit_frame.pack(fill='x', pady=(0, 15))

        ttk.Label(edit_frame, text="Select Service:").grid(row=0, column=0, sticky='w', padx=(0, 12), pady=8)
        self.edit_svc_var = tk.StringVar()
        self.edit_svc_combo = ttk.Combobox(edit_frame, textvariable=self.edit_svc_var, width=60, state='readonly')
        self.edit_svc_combo.grid(row=0, column=1, sticky='w', pady=8, padx=(0, 20))
        self.edit_svc_combo.bind("<<ComboboxSelected>>", self._load_service_for_edit)

        ttk.Label(edit_frame, text="Service Name:").grid(row=1, column=0, sticky='w', padx=(0, 12), pady=8)
        self.ent_edit_name = ttk.Entry(edit_frame, width=45)
        self.ent_edit_name.grid(row=1, column=1, sticky='w', pady=8)

        ttk.Label(edit_frame, text=f"Price ({self.CURRENCY}):").grid(row=2, column=0, sticky='w', padx=(0, 12), pady=5)
        self.ent_edit_price = ttk.Entry(edit_frame, width=12)
        self.ent_edit_price.grid(row=2, column=1, sticky='w', pady=5)

        self.lbl_original_price = ttk.Label(edit_frame, text="", foreground="#7f8c8d",
                                             font=('Segoe UI', 9, 'italic'))
        self.lbl_original_price.grid(row=2, column=1, sticky='w', padx=(180, 0), pady=5)

        btn_row = ttk.Frame(edit_frame)
        btn_row.grid(row=3, column=0, columnspan=2, padx=20, pady=12, sticky='e')

        self.btn_update_service = ttk.Button(btn_row, text="UPDATE SERVICE", style='Accent.TButton',
                                             command=self._update_selected_service, state='disabled')
        self.btn_update_service.pack(side='left', padx=(0, 12))

        self.btn_delete_service = ttk.Button(btn_row, text="DELETE SERVICE", style='Danger.TButton',
                                             command=self._delete_selected_service, state='disabled')
        self.btn_delete_service.pack(side='left')

        list_frame = ttk.LabelFrame(frame, text=" Current Services ", padding=15)
        list_frame.pack(fill='both', expand=True)

        cols = ("Service", f"Price ({self.CURRENCY})", "ID")
        container, self.tv_current_services = self._make_tree(
            list_frame, cols, height=12,
            col_widths={"Service": 320, f"Price ({self.CURRENCY})": 140, "ID": 90}
        )
        container.pack(fill='both', expand=True)
        make_sortable(self.tv_current_services, cols)

        self._refresh_service_list()
        self._refresh_edit_service_combo()

    def _refresh_service_list(self):
        data = self.model.get_all_services()
        self.tv_current_services.delete(*self.tv_current_services.get_children())
        for name, price, sid in data:
            self.tv_current_services.insert("", "end", values=(name, f"{self.CURRENCY}{price:.3f}", sid))
        self.statusbar.info(f"{len(data)} services")

    def _refresh_edit_service_combo(self):
        services = self.model.get_all_services()
        display = [f"[{sid}] {name} — {self.CURRENCY}{price:.3f}" for name, price, sid in services]
        self._edit_services_map = {d: (sid, name, price) for d, (name, price, sid) in zip(display, services)}
        self.edit_svc_combo['values'] = display
        self.edit_svc_var.set("")
        self.btn_update_service.config(state='disabled')
        self.btn_delete_service.config(state='disabled')

    def _load_service_for_edit(self, event=None):
        key = self.edit_svc_var.get()
        if not key or key not in self._edit_services_map:
            self._reset_edit_form()
            return
        sid, name, price = self._edit_services_map[key]
        self.ent_edit_name.delete(0, tk.END)
        self.ent_edit_name.insert(0, name)
        self.ent_edit_price.delete(0, tk.END)
        self.ent_edit_price.insert(0, f"{price:.3f}")
        self.lbl_original_price.config(text=f" (current: {self.CURRENCY}{price:.3f})")
        self.current_edit_service_id = sid
        self.btn_update_service.config(state='normal')
        self.btn_delete_service.config(state='normal')

    def _save_new_service(self):
        name = self.ent_add_svc_name.get().strip()
        price_str = self.ent_add_price.get().strip()
        if not name or not price_str:
            messagebox.showwarning("Required", "Service name and price are required.")
            return
        try:
            price = float(price_str)
            if price <= 0:
                raise ValueError
        except:
            messagebox.showerror("Invalid", "Price must be positive number.")
            return

        ok, msg = self.model.add_service(name, price)
        if ok:
            messagebox.showinfo("Done", msg)
            self.ent_add_svc_name.delete(0, tk.END)
            self.ent_add_price.delete(0, tk.END)
            self._refresh_all_service_data()
            self.statusbar.success(msg)
        else:
            messagebox.showerror("Error", msg)
            self.statusbar.error(msg)

    def _update_selected_service(self):
        if self.current_edit_service_id is None:
            return
        name = self.ent_edit_name.get().strip()
        price_str = self.ent_edit_price.get().strip()
        try:
            new_price = float(price_str)
            if new_price <= 0:
                raise ValueError("Price must be positive")
        except:
            messagebox.showerror("Invalid Input", "Price must be a positive number.")
            self.ent_edit_price.focus()
            return

        key = self.edit_svc_var.get()
        if key not in self._edit_services_map:
            messagebox.showerror("Error", "Service selection invalid.")
            return

        sid, old_name, old_price = self._edit_services_map[key]
        price_changed = abs(new_price - old_price) > 0.001
        name_changed = name != old_name

        if not (price_changed or name_changed):
            messagebox.showinfo("No Change", "Nothing was modified.")
            return

        if price_changed:
            confirm_msg = (
                f"You are about to update service '{old_name}':\n\n"
                f"Old price: {self.CURRENCY}{old_price:.3f}\n"
                f"New price: {self.CURRENCY}{new_price:.3f}\n\n"
                f"→ New bookings will use the updated price.\n"
                f"→ Previous / old transactions will keep their original prices.\n\n"
                f"Proceed with update?"
            )
        else:
            confirm_msg = f"Update service name to:\n\n'{name}' ?\n\n(old name: '{old_name}')"

        if not messagebox.askyesno("Confirm Update", confirm_msg):
            return

        ok, msg = self.model.update_service(self.current_edit_service_id, name, new_price)
        if ok:
            messagebox.showinfo("Success", msg + "\n\nHistorical transaction prices remain unchanged.")
            self.statusbar.success("Service updated successfully")
            self._reset_edit_form()
            self._refresh_all_service_data()
        else:
            messagebox.showerror("Error", msg)
            self.statusbar.error(msg)

    def _delete_selected_service(self):
        if self.current_edit_service_id is None:
            return
        name = self.ent_edit_name.get().strip()
        if not messagebox.askyesno("Confirm", f"Delete service '{name}' permanently?"):
            return

        ok, msg = self.model.delete_service(self.current_edit_service_id)
        if ok:
            messagebox.showinfo("Deleted", msg)
            self._reset_edit_form()
            self._refresh_all_service_data()
            self.statusbar.success(msg)
        else:
            messagebox.showerror("Cannot Delete", msg)
            self.statusbar.error(msg)

    def _reset_edit_form(self):
        self.current_edit_service_id = None
        self.edit_svc_var.set("")
        self.ent_edit_name.delete(0, tk.END)
        self.ent_edit_price.delete(0, tk.END)
        self.lbl_original_price.config(text="")
        self.btn_update_service.config(state='disabled')
        self.btn_delete_service.config(state='disabled')

    def _refresh_all_service_data(self):
        self._refresh_service_list()
        self._refresh_edit_service_combo()
        self._refresh_catalog_list()
        self._update_service_lookup()

    def _update_service_lookup(self):
        all_services = self.model.get_all_services()
        self.service_lookup = {name: (sid, price) for name, price, sid in all_services}
        self.all_service_names = sorted(self.service_lookup.keys(), key=str.lower)
        if hasattr(self, 'svc_combo') and self.svc_combo.winfo_exists():
            self.svc_combo['values'] = self.all_service_names

    def _build_booking_tab(self):
        main_frame = ttk.Frame(self.content, padding=20)
        main_frame.pack(fill='both', expand=True)

        client_frame = ttk.LabelFrame(main_frame, text=" Client & Booking Info ", padding=18)
        client_frame.pack(fill='x', pady=(0, 20))

        ttk.Label(client_frame, text="Full Name:").grid(row=0, column=0, sticky='w', padx=(0, 12), pady=8)
        self.ent_name = ttk.Entry(client_frame, width=42, font=('Segoe UI', 11))
        self.ent_name.grid(row=0, column=1, sticky='ew', pady=8)
        self.ent_name.focus()

        ttk.Label(client_frame, text="Phone:").grid(row=0, column=2, sticky='w', padx=(40, 8), pady=8)
        phone_frame = ttk.Frame(client_frame)
        phone_frame.grid(row=0, column=3, sticky='w', pady=8)

        self.cc_var = tk.StringVar(value="+968")
        cc_combo = ttk.Combobox(phone_frame, textvariable=self.cc_var, width=6, state='readonly')
        cc_combo['values'] = ["+968"]
        cc_combo.grid(row=0, column=0, padx=(0, 4))

        self.ent_phone = ttk.Entry(phone_frame, width=22, font=('Segoe UI', 11))
        self.ent_phone.grid(row=0, column=1, padx=(0, 8))

        self.lbl_client_status = ttk.Label(phone_frame, text=" ", font=('Segoe UI', 10, 'italic'))
        self.lbl_client_status.grid(row=0, column=2, padx=(12, 0), sticky='w')

        ttk.Label(client_frame, text="Staff:").grid(row=0, column=4, sticky='w', padx=(30, 12), pady=8)
        self.ent_staff = ttk.Entry(client_frame, width=20, font=('Segoe UI', 11))
        self.ent_staff.insert(0, "Admin")
        self.ent_staff.grid(row=0, column=5, sticky='w', pady=8)

        ttk.Label(client_frame, text="Date (YYYY-MM-DD):").grid(row=1, column=0, sticky='w', padx=(0, 12), pady=8)
        date_search_frame = ttk.Frame(client_frame)
        date_search_frame.grid(row=1, column=1, sticky='w', pady=8, columnspan=3)

        self.ent_date = ttk.Entry(date_search_frame, width=16, font=('Segoe UI', 11))
        self.ent_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.ent_date.grid(row=0, column=0, padx=(0, 8))

        ttk.Button(date_search_frame, text="Search Client by Phone", style='Accent.TButton',
                   command=self._search_client_by_phone).grid(row=0, column=1, padx=(8, 0), sticky='w')

        client_frame.columnconfigure(1, weight=1)

        canvas = tk.Canvas(main_frame, bg=self.colors['light'], highlightthickness=0)
        canvas.pack(side='left', fill='both', expand=True)

        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollbar.pack(side='right', fill='y')
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        scrollable_frame = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        service_frame = ttk.LabelFrame(scrollable_frame, text=" Add Services ", padding=18)
        service_frame.pack(fill='x', pady=10)

        ttk.Label(service_frame, text="Service:").grid(row=0, column=0, sticky='w', padx=(0, 12), pady=8)
        self.svc_var = tk.StringVar()
        self.svc_combo = ttk.Combobox(service_frame, textvariable=self.svc_var, width=55, state='readonly')
        self.svc_combo.grid(row=0, column=1, sticky='ew', pady=8, columnspan=3)
        self.svc_combo.bind('<<ComboboxSelected>>', self._on_service_selected)
        self.svc_combo.bind('<Return>', lambda e: [self._on_service_selected(e), self.ent_qty.focus()])

        def _on_focus_in(event):
            self.svc_combo.event_generate('<Down>')
        self.svc_combo.bind('<FocusIn>', _on_focus_in)

        self._update_service_lookup()

        ttk.Label(service_frame, text=f"Unit Price ({self.CURRENCY}):").grid(row=1, column=0, sticky='w',
                                                                              padx=(0, 12), pady=8)
        self.lbl_price = ttk.Label(service_frame, text=f"{self.CURRENCY}0.000",
                                   font=('Segoe UI', 13, 'bold'), foreground=self.colors['success'])
        self.lbl_price.grid(row=1, column=1, sticky='w', pady=8)

        ttk.Label(service_frame, text="Qty:").grid(row=1, column=2, sticky='w', padx=(30, 8), pady=8)
        self.ent_qty = ttk.Entry(service_frame, width=8)
        self.ent_qty.insert(0, "1")
        self.ent_qty.grid(row=1, column=3, sticky='w', pady=8)

        ttk.Label(service_frame, text="Notes:").grid(row=1, column=4, sticky='w', padx=(20, 8), pady=8)
        self.ent_notes = ttk.Entry(service_frame, width=50)
        self.ent_notes.grid(row=1, column=5, sticky='ew', pady=8)

        ttk.Label(service_frame, text="Payment Mode:").grid(row=1, column=6, sticky='w', padx=(30, 12), pady=8)
        self.payment_var = tk.StringVar(value="Cash")
        payment_combo = ttk.Combobox(service_frame, textvariable=self.payment_var, width=12, state="readonly")
        payment_combo['values'] = ["Cash", "Card", "Online"]
        payment_combo.grid(row=1, column=7, sticky='w', pady=8)

        btn_container = ttk.Frame(service_frame)
        btn_container.grid(row=2, column=1, columnspan=8, sticky='e', pady=12, padx=5)

        ttk.Button(btn_container, text="Add Service", style='Accent.TButton',
                   command=self._add_service_to_list).pack(side='left', padx=(0, 8))
        ttk.Button(btn_container, text="Remove", style='Danger.TButton',
                   command=self._remove_selected_service).pack(side='left', padx=(0, 12))
        ttk.Button(btn_container, text="SAVE BOOKING", style='Success.TButton',
                   command=self._save_booking).pack(side='left', padx=(0, 4))

        service_frame.columnconfigure(1, weight=2)
        service_frame.columnconfigure(5, weight=1)

        cols = ("Service", "Qty", f"Unit Price ({self.CURRENCY})", f"Subtotal ({self.CURRENCY})", "Notes",
                "Payment Mode")
        tree_frame, self.tv_services_list = self._make_tree(
            scrollable_frame, cols, height=10,
            col_widths={
                "Service": 220, "Qty": 60,
                f"Unit Price ({self.CURRENCY})": 110,
                f"Subtotal ({self.CURRENCY})": 120,
                "Notes": 220, "Payment Mode": 100
            }
        )
        tree_frame.pack(fill='both', expand=True, pady=(10, 5))

        totals_frame = ttk.Frame(scrollable_frame)
        totals_frame.pack(fill='x', pady=10)

        gt_frame = ttk.Frame(totals_frame)
        gt_frame.pack(side='left', padx=(0, 60))
        ttk.Label(gt_frame, text="Grand Total:", font=('Segoe UI', 14, 'bold')).pack(side='left', padx=(0, 10))
        self.lbl_grand_total = ttk.Label(gt_frame, text=f"{self.CURRENCY}0.000",
                                         font=('Segoe UI', 18, 'bold'), foreground=self.colors['success'])
        self.lbl_grand_total.pack(side='left')

        disc_frame = ttk.Frame(totals_frame)
        disc_frame.pack(side='left')
        ttk.Label(disc_frame, text="Discount Amount:", font=('Segoe UI', 13)).pack(side='left', padx=(0, 8))
        self.ent_bill_discount = ttk.Entry(disc_frame, width=12, justify='right')
        self.ent_bill_discount.insert(0, "0.000")
        self.ent_bill_discount.pack(side='left', padx=(0, 4))
        ttk.Label(disc_frame, text=f"{self.CURRENCY}", font=('Segoe UI', 13)).pack(side='left')

        ft_frame = ttk.Frame(totals_frame)
        ft_frame.pack(side='right')
        ttk.Label(ft_frame, text="Final Amount:", font=('Segoe UI', 15, 'bold')).pack(side='left', padx=(0, 10))
        self.lbl_final_total = ttk.Label(ft_frame, text=f"{self.CURRENCY}0.000",
                                         font=('Segoe UI', 20, 'bold'), foreground='#27ae60')
        self.lbl_final_total.pack(side='left')

        self.ent_bill_discount.bind('<KeyRelease>', lambda e: self._update_final_total())
        self.ent_bill_discount.bind('<FocusOut>', lambda e: self._update_final_total())

        action_bar = ttk.Frame(scrollable_frame)
        action_bar.pack(fill='x', pady=(10, 20))

        ttk.Button(action_bar, text="Clear All", style='Danger.TButton',
                   command=self._clear_booking_form).pack(side='right', padx=8)

        self.current_services = []

        def _on_mousewheel(event):
            try:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except tk.TclError:
                pass

        try:
            self.root.unbind("<MouseWheel>")
            self.root.unbind("<Button-4>")
            self.root.unbind("<Button-5>")
        except:
            pass

        self.root.bind("<MouseWheel>", _on_mousewheel)
        self.root.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        self.root.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))

        self.ent_phone.bind('<KeyRelease>', self._on_phone_changed)
        self.ent_phone.bind('<FocusOut>', self._on_phone_changed)

    def _on_phone_changed(self, event=None):
        self.lbl_client_status.config(text=" ", foreground="black")
        phone_num = self.ent_phone.get().strip()
        if not phone_num or len(phone_num) < 4:
            return
        full_phone = self.cc_var.get().strip() + re.sub(r'[^0-9]', '', phone_num)
        client = self.model.get_client_by_phone(full_phone)
        if client:
            cid, name, phone = client
            current_name = self.ent_name.get().strip()
            if not current_name:
                self.ent_name.delete(0, tk.END)
                self.ent_name.insert(0, name)
            self.lbl_client_status.config(
                text=f"→ Existing Client ({name})",
                foreground=self.colors['success']
            )
            self.statusbar.info(f"Existing client detected: {name}")
        else:
            self.lbl_client_status.config(
                text="→ New Client",
                foreground=self.colors['accent']
            )
            self.statusbar.info("New client – please enter/verify name")

    def _on_service_selected(self, event=None):
        name = self.svc_var.get().strip()
        if name in self.service_lookup:
            _, price = self.service_lookup[name]
            self.lbl_price.config(text=self._format_currency(price))
        else:
            self.lbl_price.config(text=f"{self.CURRENCY}0.000")

    def _format_currency(self, value):
        return f"{self.CURRENCY}{value:,.3f}"

    def _search_client_by_phone(self):
        phone_num = self.ent_phone.get().strip()
        if not phone_num:
            messagebox.showwarning("Input required", "Please enter a phone number first.")
            self.ent_phone.focus()
            return
        full_phone = self.cc_var.get().strip() + re.sub(r'[^0-9]', '', phone_num)
        client = self.model.get_client_by_phone(full_phone)
        if client:
            cid, name, phone = client
            self.ent_name.delete(0, tk.END)
            self.ent_name.insert(0, name)
            self.lbl_client_status.config(text=f"→ Existing Client ({name})", foreground=self.colors['success'])
            self.statusbar.success(f"Client found: {name}")
            messagebox.showinfo("Found", f"Existing client:\n{name}\n{phone}")
        else:
            self.lbl_client_status.config(text="→ New Client", foreground=self.colors['accent'])
            self.statusbar.info("New client – enter name")
            messagebox.showinfo("New Client", "No record found.\nPlease enter full name.")

    def _add_service_to_list(self):
        name = self.svc_var.get().strip()
        if not name or name not in self.service_lookup:
            messagebox.showwarning("Required", "Select a valid service from list.")
            return
        try:
            qty = int(self.ent_qty.get().strip() or "1")
            if qty < 1:
                qty = 1
        except:
            messagebox.showwarning("Invalid", "Quantity must be number ≥ 1")
            return

        sid, unit_price = self.service_lookup[name]
        subtotal = unit_price * qty
        notes = self.ent_notes.get().strip()
        payment = self.payment_var.get()

        self.current_services.append((sid, name, unit_price, qty, subtotal, notes, payment))

        self.tv_services_list.insert("", "end", values=(
            name, qty,
            self._format_currency(unit_price),
            self._format_currency(subtotal),
            notes, payment
        ))

        self._update_grand_total()
        self._update_final_total()

        self.svc_var.set("")
        self.lbl_price.config(text=f"{self.CURRENCY}0.000")
        self.ent_qty.delete(0, tk.END)
        self.ent_qty.insert(0, "1")
        self.ent_notes.delete(0, tk.END)

    def _remove_selected_service(self):
        sel = self.tv_services_list.selection()
        if not sel:
            return
        if not messagebox.askyesno("Confirm", "Remove selected service?"):
            return
        idx = self.tv_services_list.index(sel[0])
        del self.current_services[idx]
        self.tv_services_list.delete(sel)
        self._update_grand_total()
        self._update_final_total()

    def _update_grand_total(self):
        total = sum(item[4] for item in self.current_services)
        self.lbl_grand_total.config(text=self._format_currency(total))
        self._update_final_total()

    def _update_final_total(self):
        try:
            discount = float(self.ent_bill_discount.get() or 0)
        except:
            discount = 0.0
            self.ent_bill_discount.delete(0, tk.END)
            self.ent_bill_discount.insert(0, "0.000")
        grand = sum(item[4] for item in self.current_services)
        final = max(0.0, grand - discount)
        self.lbl_final_total.config(text=self._format_currency(final))

    def _clear_booking_form(self):
        if not messagebox.askyesno("Confirm", "Clear whole form?"):
            return
        self.ent_name.delete(0, tk.END)
        self.ent_phone.delete(0, tk.END)
        self.lbl_client_status.config(text=" ")
        self.ent_staff.delete(0, tk.END)
        self.ent_staff.insert(0, "Admin")
        self.ent_date.delete(0, tk.END)
        self.ent_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.ent_bill_discount.delete(0, tk.END)
        self.ent_bill_discount.insert(0, "0.000")
        self.current_services.clear()
        self.tv_services_list.delete(*self.tv_services_list.get_children())
        self._update_grand_total()
        self.statusbar.info("Form cleared")

    def _validate_oman_phone(self, full_phone):
        return bool(re.match(r'^\+968[79]\d{7}$', full_phone))

    def _save_booking(self):
        name = self.ent_name.get().strip()
        if not name:
            messagebox.showerror("Error", "Client name is required.")
            return

        cc = self.cc_var.get().strip()
        phone_num = re.sub(r'[^0-9]', '', self.ent_phone.get().strip())
        phone = cc + phone_num

        if not self._validate_oman_phone(phone):
            if not messagebox.askyesno("Warning", f"Phone {phone} looks unusual.\nSave anyway?"):
                return

        client = self.model.get_client_by_phone(phone)
        is_existing = bool(client)

        staff_name = self.ent_staff.get().strip() or "Admin"
        date_str = self.ent_date.get().strip()

        if not re.match(r'^\d{4}-\d{2}-\d{2}$', date_str):
            messagebox.showerror("Error", "Use date format: YYYY-MM-DD")
            return

        if not self.current_services:
            messagebox.showwarning("Error", "Add at least one service.")
            return

        try:
            discount_amount = float(self.ent_bill_discount.get() or 0)
            if discount_amount < 0:
                discount_amount = 0
        except:
            discount_amount = 0

        self.last_bill_discount_amount = discount_amount

        confirm_msg = (f"Save booking for {name}?\nPhone: {phone}\n"
                       f"Client: {'EXISTING' if is_existing else 'NEW'}")
        if not messagebox.askyesno("Confirm Booking", confirm_msg):
            return

        full_datetime = f"{date_str} {datetime.now().strftime('%H:%M:%S')}"
        client_id = self.model.add_client(name, phone)
        staff_id = self.model.get_or_create_staff(staff_name)

        duplicates = []
        for sid, svc_name, _, _, _, _, _ in self.current_services:
            if self.model.check_duplicate_booking(client_id, date_str, sid):
                duplicates.append(svc_name)

        if duplicates and not messagebox.askyesno("Duplicate Warning",
                                                   f"Already booked today:\n{', '.join(duplicates)}\n\nContinue anyway?"):
            return

        for sid, _, _, qty, subtotal, notes, payment_mode in self.current_services:
            self.model.add_transaction(client_id, full_datetime, sid, qty, subtotal, notes, staff_id, payment_mode)

        messagebox.showinfo("Success",
                            f"Booking saved successfully!\n\n"
                            f"Client: {name} ({'Existing' if is_existing else 'New'})\n"
                            f"Phone: {phone}\n"
                            f"Date: {date_str}\n"
                            f"Services: {len(self.current_services)}\n"
                            f"Grand Total: {self.lbl_grand_total.cget('text')}\n"
                            f"Discount: {self._format_currency(discount_amount)}\n"
                            f"Final: {self.lbl_final_total.cget('text')}")

        self.statusbar.success(f"Saved → {name}")
        self._clear_booking_form()

    def _build_reports_tab(self):
        frame = ttk.Frame(self.content, padding=20)
        frame.pack(fill='both', expand=True)

        search_frame = ttk.LabelFrame(frame, text=" Search Filters ", padding=15)
        search_frame.pack(fill='x', pady=(0, 15))

        ttk.Label(search_frame, text="Phone:").grid(row=0, column=0, sticky='w', padx=(0, 8), pady=6)
        self.srch_phone = ttk.Entry(search_frame, width=20)
        self.srch_phone.grid(row=0, column=1, sticky='w', pady=6)

        ttk.Label(search_frame, text="Name:").grid(row=0, column=2, sticky='w', padx=(30, 8), pady=6)
        self.srch_name = ttk.Entry(search_frame, width=24)
        self.srch_name.grid(row=0, column=3, sticky='w', pady=6)

        ttk.Label(search_frame, text="Payment Mode:").grid(row=0, column=4, sticky='w', padx=(40, 8), pady=6)
        self.srch_payment = ttk.Combobox(search_frame, width=12, state="readonly")
        self.srch_payment['values'] = ["All", "Cash", "Card", "Online", "Other"]
        self.srch_payment.current(0)  # default = All
        self.srch_payment.grid(row=0, column=5, sticky='w', pady=6)

        ttk.Label(search_frame, text="From:").grid(row=1, column=0, sticky='w', padx=(0, 8), pady=6)
        self.srch_from = ttk.Entry(search_frame, width=16)
        self.srch_from.insert(0, datetime.now().strftime("%Y-%m-01"))
        self.srch_from.grid(row=1, column=1, sticky='w', pady=6)

        ttk.Label(search_frame, text="To:").grid(row=1, column=2, sticky='w', padx=(30, 8), pady=6)
        self.srch_to = ttk.Entry(search_frame, width=16)
        self.srch_to.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.srch_to.grid(row=1, column=3, sticky='w', pady=6)

        btn_frame = ttk.Frame(search_frame)
        btn_frame.grid(row=2, column=0, columnspan=6, pady=12, sticky='w')

        ttk.Button(btn_frame, text="Search", style='Accent.TButton',
                   command=self._perform_search).pack(side='left', padx=6)
        ttk.Button(btn_frame, text="Today",
                   command=lambda: self._set_quick_range("today")).pack(side='left', padx=4)
        ttk.Button(btn_frame, text="This Month",
                   command=lambda: self._set_quick_range("month")).pack(side='left', padx=4)
        ttk.Button(btn_frame, text="Export CSV", style='Success.TButton',
                   command=lambda: self._export_csv(self.tv_search,
                                                    ("S.No", "ID", "Name", "Phone", "Date", "Services", "Total Qty",
                                                     f"Amount ({self.CURRENCY})", "Notes", "Staff",
                                                     "Payment Modes"),
                                                    "bookings_export.csv")).pack(side='left', padx=12)

        table_container = ttk.Frame(frame)
        table_container.pack(fill='both', expand=True, pady=8)

        tv_frame = ttk.Frame(table_container)
        tv_frame.pack(fill='both', expand=True)

        cols = ("S.No", "ID", "Name", "Phone", "Date", "Services", "Total Qty",
                f"Amount ({self.CURRENCY})", "Notes", "Staff", "Payment Modes")
        self.tv_search = ttk.Treeview(tv_frame, columns=cols, show='headings', height=12)

        vsb = ttk.Scrollbar(tv_frame, orient="vertical", command=self.tv_search.yview)
        vsb.pack(side='right', fill='y')
        hsb = ttk.Scrollbar(tv_frame, orient="horizontal", command=self.tv_search.xview)
        hsb.pack(side='bottom', fill='x')

        self.tv_search.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tv_search.pack(side='left', fill='both', expand=True)

        col_widths = {
            "S.No": 60,
            "ID": 60,
            "Name": 150,
            "Phone": 120,
            "Date": 110,
            "Services": 240,
            "Total Qty": 80,
            f"Amount ({self.CURRENCY})": 120,
            "Notes": 160,
            "Staff": 100,
            "Payment Modes": 110
        }
        for col in cols:
            self.tv_search.heading(col, text=col)
            self.tv_search.column(col, width=col_widths.get(col, 130), anchor='w', stretch=True)

        make_sortable(self.tv_search, cols)

        summary_frame = ttk.Frame(frame)
        summary_frame.pack(fill='x', pady=15)

        revenue_customers_frame = ttk.Frame(summary_frame)
        revenue_customers_frame.pack(side='left', padx=40)

        customer_frame = ttk.Frame(revenue_customers_frame)
        customer_frame.pack(side='left', padx=(0, 60))
        ttk.Label(customer_frame, text="Unique Customers:", font=('Segoe UI', 12)).pack(anchor='w')
        self.lbl_customer_count = ttk.Label(customer_frame, text="0",
                                             font=('Segoe UI', 16, 'bold'), foreground=self.colors['success'])
        self.lbl_customer_count.pack(anchor='w')

        revenue_frame = ttk.Frame(revenue_customers_frame)
        revenue_frame.pack(side='left')
        ttk.Label(revenue_frame, text="Total Revenue:", font=('Segoe UI', 12)).pack(anchor='w')
        self.lbl_total_revenue = ttk.Label(revenue_frame, text=f"{self.CURRENCY}0.000",
                                            font=('Segoe UI', 16, 'bold'), foreground=self.colors['success'])
        self.lbl_total_revenue.pack(anchor='w')

        right_frame = ttk.Frame(summary_frame)
        right_frame.pack(side='right', padx=40)

        ttk.Label(right_frame, text="Payment Breakdown:", font=('Segoe UI', 12, 'bold')).pack(anchor='w',
                                                                                              pady=(0, 8))
        payment_row = ttk.Frame(right_frame)
        payment_row.pack(fill='x', pady=4)

        self.payment_labels = {}
        modes = ["Cash", "Card", "Online", "Other"]
        for mode in modes:
            mode_frame = ttk.Frame(payment_row)
            mode_frame.pack(side='left', padx=25)
            ttk.Label(mode_frame, text=mode + ":", font=('Segoe UI', 11, 'bold')).pack(anchor='w')
            lbl = ttk.Label(mode_frame, text=f"{self.CURRENCY}0.000", font=('Segoe UI', 13))
            lbl.pack(anchor='w')
            self.payment_labels[mode] = lbl

        total_pay_frame = ttk.Frame(right_frame)
        total_pay_frame.pack(fill='x', pady=(12, 0))
        ttk.Label(total_pay_frame, text="Total Payments:", font=('Segoe UI', 11, 'bold')).pack(side='left',
                                                                                               padx=(0, 10))
        self.lbl_total_payments = ttk.Label(total_pay_frame, text=f"{self.CURRENCY}0.000",
                                             font=('Segoe UI', 13, 'bold'))
        self.lbl_total_payments.pack(side='left')

        self._perform_search()

    def _set_quick_range(self, period):
        today = datetime.now()
        if period == "today":
            d = today.strftime("%Y-%m-%d")
            self.srch_from.delete(0, tk.END)
            self.srch_from.insert(0, d)
            self.srch_to.delete(0, tk.END)
            self.srch_to.insert(0, d)
        elif period == "month":
            first = today.replace(day=1)
            self.srch_from.delete(0, tk.END)
            self.srch_from.insert(0, first.strftime("%Y-%m-%d"))
            self.srch_to.delete(0, tk.END)
            self.srch_to.insert(0, today.strftime("%Y-%m-%d"))
        self._perform_search()

    def _perform_search(self):
        fr = self.srch_from.get().strip() or "2000-01-01"
        to = self.srch_to.get().strip() or datetime.now().strftime("%Y-%m-%d")
        phone = self.srch_phone.get().strip()
        name  = self.srch_name.get().strip()
        payment = self.srch_payment.get()

        grouped_rows = self.model.get_transactions_grouped(fr, to, phone, name, payment_filter=payment)
        self.tv_search.delete(*self.tv_search.get_children())

        total_revenue = 0.0
        unique_customers = set()

        for index, row in enumerate(grouped_rows, start=1):
            trans_id, cname, cphone, vdate, services, qty, amount, notes, staff_list, payment_modes_str = row
            self.tv_search.insert("", "end", values=(
                index,
                trans_id,
                cname,
                cphone,
                vdate,
                services or "",
                qty or 0,
                self._format_currency(amount),
                notes or "",
                staff_list or "Unknown",
                payment_modes_str or "Cash"
            ))
            total_revenue += amount
            unique_customers.add(cphone)

        detailed_rows = self.model.get_transactions(fr, to, phone, name, payment_filter=payment)

        payment_totals = {"Cash": 0.0, "Card": 0.0, "Online": 0.0, "Other": 0.0}
        for row in detailed_rows:
            try:
                amt = float(row[6] or 0)
            except (ValueError, TypeError):
                amt = 0.0
            mode = str(row[9] or "Cash").strip()
            if mode in payment_totals:
                payment_totals[mode] += amt
            else:
                payment_totals["Other"] += amt

        try:
            self.lbl_customer_count.config(text=str(len(unique_customers)))
            self.lbl_total_revenue.config(text=self._format_currency(total_revenue))

            for mode, lbl in self.payment_labels.items():
                lbl.config(text=self._format_currency(payment_totals.get(mode, 0.0)))

            total_payments = sum(payment_totals.values())
            self.lbl_total_payments.config(text=self._format_currency(total_payments))
        except Exception as e:
            print("Summary UI update error:", str(e))
            self.statusbar.error("Could not update summary labels")

        filter_text = f" • payment: {payment}" if payment != "All" else ""
        self.statusbar.info(
            f"{len(grouped_rows)} visits • "
            f"{len(unique_customers)} customers • "
            f"{self._format_currency(total_revenue)}{filter_text}"
        )

    def _build_logs_tab(self):
        frame = ttk.Frame(self.content, padding=20)
        frame.pack(fill='both', expand=True)

        range_frame = ttk.LabelFrame(frame, text=" Filters & Date Range ", padding=15)
        range_frame.pack(fill='x', pady=(0, 15))

        ttk.Label(range_frame, text="Staff Name:").grid(row=0, column=0, sticky='w', padx=(0, 8), pady=6)
        self.log_staff = ttk.Entry(range_frame, width=24)
        self.log_staff.grid(row=0, column=1, sticky='w', pady=6, padx=(0, 30))

        ttk.Label(range_frame, text="From:").grid(row=0, column=2, sticky='w', padx=(0, 8), pady=6)
        self.log_from = ttk.Entry(range_frame, width=16)
        self.log_from.insert(0, "2024-01-01")
        self.log_from.grid(row=0, column=3, sticky='w', pady=6)

        ttk.Label(range_frame, text="To:").grid(row=0, column=4, sticky='w', padx=(30, 8), pady=6)
        self.log_to = ttk.Entry(range_frame, width=16)
        self.log_to.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.log_to.grid(row=0, column=5, sticky='w', pady=6)

        btn_f = ttk.Frame(frame)
        btn_f.pack(pady=12)

        ttk.Button(btn_f, text="Load / Filter", style='Accent.TButton',
                   command=self._load_transaction_log).pack(side='left', padx=6)

        ttk.Button(btn_f, text="Export CSV", style='Success.TButton',
                   command=lambda: self._export_csv(self.tv_logs,
                                                    ("S.No", "ID", "Name", "Phone", "Date", "Services", "Total Qty",
                                                     f"Amount ({self.CURRENCY})", "Notes", "Staff",
                                                     "Payment Modes"),
                                                    "transaction_log.csv")).pack(side='left', padx=12)

        # Updated columns - added "S.No" at the beginning
        cols = ("S.No", "ID", "Name", "Phone", "Date", "Services", "Total Qty",
                f"Amount ({self.CURRENCY})", "Notes", "Staff", "Payment Modes")

        container, self.tv_logs = self._make_tree(frame, cols, height=18,
                                                  col_widths={
                                                      "S.No": 60,
                                                      "ID": 60,
                                                      "Name": 150,
                                                      "Phone": 120,
                                                      "Date": 110,
                                                      "Services": 240,
                                                      "Total Qty": 80,
                                                      f"Amount ({self.CURRENCY})": 120,
                                                      "Notes": 160,
                                                      "Staff": 100,
                                                      "Payment Modes": 110
                                                  })
        container.pack(fill='both', expand=True, pady=5)
        make_sortable(self.tv_logs, cols)

    def _load_transaction_log(self):
        fr    = self.log_from.get().strip()  or "2000-01-01"
        to    = self.log_to.get().strip()    or datetime.now().strftime("%Y-%m-%d")
        staff = self.log_staff.get().strip()

        rows = self.model.get_transactions_grouped(fr, to, staff_filter=staff)

        self.tv_logs.delete(*self.tv_logs.get_children())

        # Add serial number when inserting rows
        for index, row in enumerate(rows, start=1):
            trans_id, cname, phone, vdate, services, qty, amount, notes, staff_list, payment_list = row
            self.tv_logs.insert("", "end", values=(
                index,                  # ← S.No added here
                trans_id,
                cname,
                phone,
                vdate,
                services or "",
                qty or 0,
                self._format_currency(amount),
                (notes or "").strip(),
                staff_list or "Unknown",
                payment_list or "Cash"
            ))

        count = len(rows)
        filter_info = f" (staff: {staff})" if staff else ""
        self.statusbar.info(f"Loaded {count} visit records{filter_info}")

    def _build_reminders_tab(self):
        frame = ttk.Frame(self.content, padding=20)
        frame.pack(fill='both', expand=True)

        info_lbl = ttk.Label(frame,
                              text="Important:\n1) Make sure WhatsApp Web is logged in at https://web.whatsapp.com\n"
                                   "2) Keep the browser tab visible & not minimized\n"
                                   "3) Do NOT move mouse/keyboard during sending",
                              foreground='#d35400', font=('Segoe UI', 10, 'italic'),
                              wraplength=900, justify='left')
        info_lbl.pack(pady=(0, 20))

        rem_frame = ttk.LabelFrame(frame, text=" Send WhatsApp Reminders ", padding=18)
        rem_frame.pack(fill='x', pady=(0, 20))

        ttk.Label(rem_frame, text="Date:").grid(row=0, column=0, sticky='w', padx=(0, 12), pady=10)
        self.rem_date = ttk.Entry(rem_frame, width=16)
        self.rem_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.rem_date.grid(row=0, column=1, sticky='w', pady=10)

        ttk.Button(rem_frame, text="Load Clients", style='Accent.TButton',
                   command=self._load_reminder_clients).grid(row=0, column=2, padx=15, pady=10, sticky='w')

        ttk.Label(rem_frame, text="Message:").grid(row=1, column=0, sticky='nw', padx=(0, 12), pady=10)
        self.rem_message = tk.Text(rem_frame, width=70, height=10, font=('Segoe UI', 10), wrap='word')
        self.rem_message.grid(row=1, column=1, columnspan=2, sticky='ew', pady=10)

        default_body = (
            "Dear {name},\n\n"
            "Thank you for visiting Aara Beauty Salon!\n"
            "We hope you loved your experience 💆‍♀️✨\n"
            "See you again soon insha'Allah!\n\n"
        )
        self.rem_message.insert(tk.END, default_body)
        self.signature_text = "\nWarm regards,\nAara Beauty Team"
        self.rem_message.insert(tk.END, self.signature_text)

        self.signature_tag = "protected_signature"
        body_lines = len(default_body.splitlines())
        start_idx = f"{body_lines + 1}.0"
        self.rem_message.tag_add(self.signature_tag, start_idx, tk.END)
        self.rem_message.tag_config(self.signature_tag, foreground="#555555", background="#f8f9fa",
                                     selectbackground="#d0d0d0")

        self.rem_message.bind("<Key>", self._protect_signature)
        self.rem_message.bind("<BackSpace>", self._protect_signature)
        self.rem_message.bind("<Delete>", self._protect_signature)
        self.rem_message.bind("<Control-v>", self._protect_signature)
        self.rem_message.bind("<Button-1>", self._jump_cursor_before_signature)

        btn_frame = ttk.Frame(rem_frame)
        btn_frame.grid(row=2, column=1, columnspan=2, sticky='e', pady=15)

        ttk.Button(btn_frame, text="Send Test Message (to my number)",
                   style='Success.TButton', command=self._send_test_whatsapp).pack(side='left', padx=(0, 15))

        send_text = "Send Reminders (WhatsApp)" if PYWHATKIT_AVAILABLE else "pywhatkit not installed"
        self.btn_send_reminders = ttk.Button(btn_frame, text=send_text,
                                              style='Accent.TButton' if PYWHATKIT_AVAILABLE else 'Danger.TButton',
                                              command=self._send_reminders,
                                              state='normal' if PYWHATKIT_AVAILABLE else 'disabled')
        self.btn_send_reminders.pack(side='left')

        if not PYWHATKIT_AVAILABLE:
            ttk.Label(rem_frame,
                      text="⚠️ Install pywhatkit first: pip install pywhatkit",
                      foreground=self.colors['danger'], font=('Segoe UI', 10, 'bold')).grid(
                row=3, column=1, columnspan=2, sticky='w', pady=8)

        cols = ("ID", "Name", "Phone")
        container, self.tv_rem_clients = self._make_tree(frame, cols, height=16,
                                                          col_widths={"ID": 90, "Name": 340, "Phone": 220})
        container.pack(fill='both', expand=True, pady=5)

    def _protect_signature(self, event):
        try:
            cursor_pos = self.rem_message.index(tk.INSERT)
            ranges = self.rem_message.tag_ranges(self.signature_tag)
            if not ranges:
                return None
            protected_start = ranges[0]
            if self.rem_message.compare(cursor_pos, ">=", protected_start):
                if event.keysym in ('Left', 'Right', 'Up', 'Down', 'Home', 'End', 'Prior', 'Next'):
                    return None
                if event.keysym in ('BackSpace', 'Delete') or event.char or (
                        event.keysym == 'v' and event.state & 0x4):
                    if event.keysym == 'BackSpace' and self.rem_message.compare(cursor_pos, "==", protected_start):
                        return None
                    return "break"
        except:
            pass
        return None

    def _jump_cursor_before_signature(self, event):
        try:
            click_pos = self.rem_message.index(f"@{event.x},{event.y}")
            ranges = self.rem_message.tag_ranges(self.signature_tag)
            if not ranges:
                return None
            protected_start = ranges[0]
            if self.rem_message.compare(click_pos, ">=", protected_start):
                self.rem_message.mark_set(tk.INSERT, protected_start)
                self.rem_message.see(tk.INSERT)
                return "break"
        except:
            pass
        return None

    def _send_test_whatsapp(self):
        if not PYWHATKIT_AVAILABLE:
            messagebox.showerror("Missing", "pywhatkit is not installed.\nRun: pip install pywhatkit")
            return

        test_phone = simpledialog.askstring("Test Message",
                                            "Enter YOUR phone number for testing\n(format: +968xxxxxxxxx)",
                                            initialvalue="+968")
        if not test_phone:
            return

        test_phone = str(test_phone).strip()
        if not re.match(r'^\+968[79]\d{7}$', test_phone):
            messagebox.showwarning("Format", "Please use format: +968xxxxxxxxx")
            return

        test_msg = "TEST from Aara Beauty Salon Software\n\nThis is only a test message. Please ignore."
        self.statusbar.info(f"Sending test to {test_phone} ...")
        self.root.update_idletasks()

        success, err = send_whatsapp_stable(test_phone, test_msg)
        if success:
            self.statusbar.success("Test message sent!")
            messagebox.showinfo("Success", "Test message sent successfully!\nCheck WhatsApp.")
        else:
            self.statusbar.error("Test failed")
            messagebox.showerror("Failed", f"Could not send test.\n\nError:\n{err}")

    def _load_reminder_clients(self):
        date_str = self.rem_date.get().strip()
        if not date_str:
            messagebox.showwarning("Required", "Enter date (YYYY-MM-DD)")
            return

        clients = self.model.get_clients_on_date(date_str)
        self.tv_rem_clients.delete(*self.tv_rem_clients.get_children())
        for cid, name, phone in clients:
            self.tv_rem_clients.insert("", "end", values=(cid, name, str(phone)))

        self.statusbar.info(f"{len(clients)} clients found on {date_str}")

    def _send_reminders(self):
        if not PYWHATKIT_AVAILABLE:
            messagebox.showerror("Missing", "pywhatkit not installed.")
            return

        template = self.rem_message.get("1.0", tk.END).rstrip()
        if not template:
            messagebox.showwarning("Required", "Please enter a message template.")
            return

        clients = []
        for item in self.tv_rem_clients.get_children():
            values = self.tv_rem_clients.item(item)["values"]
            clients.append((str(values[1]), str(values[2])))

        if not clients:
            messagebox.showinfo("No Clients", "No clients to remind on this date.")
            return

        if not messagebox.askyesno("Confirm Send",
                                    f"Send {len(clients)} reminder messages?\n\n"
                                    f"Keep browser focused & don't touch mouse/keyboard!"):
            return

        self.statusbar.info("Opening WhatsApp Web... Please scan QR if needed")
        webbrowser.open("https://web.whatsapp.com")
        time.sleep(25)

        sent = 0
        failed = 0
        errors = []

        self.statusbar.info(f"Sending {len(clients)} messages... Do NOT minimize browser")
        self.root.update_idletasks()

        for i, (name, phone) in enumerate(clients, 1):
            try:
                msg = template.format(name=name)
                success, err = send_whatsapp_stable(phone, msg)
                if success:
                    sent += 1
                    self.statusbar.success(f"Sent {i}/{len(clients)} - {name}")
                else:
                    failed += 1
                    errors.append(f"{phone} ({name}): {err}")
                    self.statusbar.error(f"Failed {i}/{len(clients)} - {name}")
                time.sleep(2)
            except Exception as e:
                failed += 1
                errors.append(f"{phone} ({name}): {str(e)}")
                self.statusbar.error(f"Exception on {name}")

            self.root.update_idletasks()

        result_msg = f"Finished!\nSent: {sent}\nFailed: {failed}\nTotal: {len(clients)}"
        if errors:
            result_msg += "\n\nLast few errors:\n" + "\n".join(errors[-5:])

        messagebox.showinfo("Reminders Complete", result_msg)

        if failed == 0:
            self.statusbar.success(f"All {sent} messages sent successfully")
        elif sent > 0:
            self.statusbar.info(f"Partial success: {sent}/{len(clients)} sent")
        else:
            self.statusbar.error("Failed to send any messages")

    def _export_csv(self, tv, cols, default_filename):
        if not tv or not tv.winfo_exists():
            messagebox.showwarning("Error", "Table not available.")
            return

        rows = [tv.item(iid)['values'] for iid in tv.get_children()]
        if not rows:
            messagebox.showinfo("No Data", "Nothing to export.")
            return

        from tkinter.filedialog import asksaveasfilename
        path = asksaveasfilename(
            defaultextension=".csv",
            initialfile=default_filename,
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if not path:
            return

        try:
            with open(path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                writer.writerow(cols)
                writer.writerows(rows)
            messagebox.showinfo("Done", f"Saved:\n{path}")
            self.statusbar.success(f"Exported {len(rows)} rows")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.statusbar.error(str(e))


if __name__ == "__main__":
    create_db()
    root = tk.Tk()
    app = ProfessionalSalonApp(root)
    root.mainloop()