import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import logging
import os
import shutil
import json
import pandas as pd
import numpy as np
from openpyxl import Workbook
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import pyodbc
from tkcalendar import DateEntry
from decimal import Decimal, ROUND_HALF_UP # Import Decimal for calculations
import time
import threading
import threading
import logging
from tkinter import Toplevel, Label

# ---------------- Global Constants (Theming) ----------------
BACKGROUND_COLOR = "#F8F9FA"
CARD_COLOR       = "white"
PRIMARY_COLOR    = "#3498DB"
PRIMARY_HOVER    = "#2980B9"
DANGER_COLOR     = "#E74C3C"
DANGER_HOVER     = "#c0392b"
SUCCESS_COLOR    = "#27AE60"
SUCCESS_HOVER    = "#229954"
TEXT_COLOR       = "#2C3E50"
SHADOW_COLOR     = "#d3d3d3"
FONT_FAMILY      = "Arial"

# ---------------- Performance Optimization ----------------
# Connection management for database connections
_last_load_time = 0
_cache_duration = 30  # Cache data for 30 seconds

def get_db_connection():
    """Get a fresh database connection."""
    cfg = system_config["database"]["mssql"]
    return connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])

def reset_connection_pool():
    """Reset connection pool (kept for compatibility)."""
    pass

# ---------------- Logging Setup ----------------
logging.basicConfig(
    filename="app.log",
    level=logging.INFO,
    format="%(asctime)s:%(levelname)s:%(message)s"
)

# ---------------- Global Data Storage ----------------
# Schema: [Email, Entry Date, Month, Year, Unit, Emission Category,
#          Emission Name, Emission Type, Sub_Emission_Name, Factor, Value, Total, Remarks, Document, RecordID]
# Note: When loaded from view, Sub_Emission_Name is not included, so view schema is:
#       [Email, Entry Date, Month, Year, Unit, Emission Category,
#        Emission Name, Emission Type, Factor, Value, Total, Remarks, Document, RecordID]
emission_records = []
document_logs    = []
record_id_counter= 0
# ---------------- System Configuration ----------------
system_config = {
    "company_name": "RMX Joss",
    "document_base": r"C:\Users\Public\RMXJoss",
    "units": ["C-49", "B-37", "C-91", "2B-4"],
    "scope_factors": {
        "Fuel": {"Diesel": 2.54603, "Petrol": 2.296, "PNG": 2.02266, "LPG": 1.55537},
        "Refrigerants": {"R-22": 1810, "R-410A": 2088, "R32": 675},
        "Electricity": {"Electricity": 0.6727}
    },
    "users": {
        "admin": {"email": "a", "password": "a", "role": "Admin"},
        "manager": [],
        "employee": []
    },
    "database": {
        "type": "MSSQL",
        "mssql": {
            "server": "STANDBYSERVER",
            "database": "RMXCarbonDB",
            "user": "sa",
            "password": "rmx@2017"
        }
    }
}

# ---------------- Config Persistence ----------------
CONFIG_FILE = os.path.join(system_config["document_base"], "config.json")

def save_config():
    try:
        os.makedirs(system_config["document_base"], exist_ok=True)
        with open(CONFIG_FILE, "w") as f:
            json.dump(system_config, f, indent=4)
        logging.info("Configuration saved.")
    except Exception as e:
        logging.error("Error saving config: " + str(e))

def load_config():
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r") as f:
                loaded = json.load(f)
            system_config.update(loaded)
            # Ensure new defaults exist even if older config.json overrides them
            try:
                system_config["scope_factors"].setdefault("Refrigerants", {})
                system_config["scope_factors"]["Refrigerants"].setdefault("R32", 675)
            except Exception:
                pass
            logging.info("Configuration loaded.")
        else:
            save_config()
    except Exception as e:
        logging.error("Error loading config: " + str(e))

# ---------------- Helpers ----------------
def update_total_value(factor, value_str):
    try:
        v = float(value_str)
        return f"{factor * v:.2f}"
    except:
        return "0.00"

def get_user_role(email):
    """Get user role from database"""
    try:
        conn = get_db_connection()
        if not conn:
            return "Employee"  # Default fallback
        
        cursor = conn.cursor()
        cursor.execute("SELECT Role FROM Users WHERE Username = ?", (email,))
        result = cursor.fetchone()
        cursor.close()
        conn.close()
        
        if result:
            return result[0]
        return "Employee"  # Default fallback
    except Exception as e:
        logging.error(f"Error getting user role: {str(e)}")
        return "Employee"  # Default fallback

def authenticate_user(email, password):
    """Authenticate user against database"""
    try:
        conn = get_db_connection()
        if not conn:
            return None
        
        cursor = conn.cursor()
        cursor.execute("SELECT Role, Username, company_unit FROM Users WHERE Username = ? AND Password = ?", 
                      (email, password))
        result = cursor.fetchone()
        cursor.close()
        conn.close()
        
        if result:
            return {
                'role': result[0],
                'username': result[1],
                'company_unit': result[2]
            }
        return None
    except Exception as e:
        logging.error(f"Error authenticating user: {str(e)}")
        return None

# ---------------- MSSQL Connection ----------------
def connect_mssql(server, database, user, password):
    try:
        # Try the most common connection string first
        conn_str = f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={server};DATABASE={database};UID={user};PWD={password};TrustServerCertificate=yes;Connection Timeout=30;"
        conn = pyodbc.connect(conn_str)
        logging.info("Connected to MSSQL")
        return conn
    except pyodbc.Error as e:
        logging.error(f"MSSQL connection error: {str(e)}")
        
        # Try alternative connection methods
        try:
            # Try with port specification
            conn_str = f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={server},1433;DATABASE={database};UID={user};PWD={password};TrustServerCertificate=yes;Connection Timeout=30;"
            conn = pyodbc.connect(conn_str)
            logging.info("Connected to MSSQL with port specification")
            return conn
        except:
            pass
            
        messagebox.showerror("Database Error", f"Failed to connect to database: {str(e)}")
        return None

def init_db():
    cfg = system_config["database"]["mssql"]
    conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
    if not conn:
        return
    create_sql = """
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='EmissionRecords_scope_1_2' AND xtype='U')
    BEGIN
      CREATE TABLE EmissionRecords_scope_1_2 (
        record_id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255) NOT NULL,
        entry_date DATE NOT NULL,
        month NVARCHAR(50) NOT NULL,
        year NVARCHAR(10) NOT NULL,
        company_unit NVARCHAR(50) NOT NULL,
        emission_category NVARCHAR(50) NOT NULL,
        emission_name NVARCHAR(50) NOT NULL,
        emission_type NVARCHAR(50) NOT NULL,
        sub_emission_name NVARCHAR(100),
        factor NUMERIC(18,4) NOT NULL,
        value NUMERIC(18,4) NOT NULL,
        total NUMERIC(18,4) NOT NULL,
        remarks NVARCHAR(500),
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END
    ELSE
    BEGIN
      -- Add Sub_Emission_Name column if it doesn't exist
      IF NOT EXISTS (SELECT * FROM INFORMATION_SCHEMA.COLUMNS 
                     WHERE TABLE_NAME = 'EmissionRecords_scope_1_2' AND COLUMN_NAME = 'sub_emission_name')
      BEGIN
        ALTER TABLE EmissionRecords_scope_1_2 ADD sub_emission_name NVARCHAR(100);
      END
    END

    -- NOTE: intentionally NOT dropping or recreating the EmissionRecords VIEW here.
    -- You already have the view in the database, so we won't touch it in this script.

    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='solar_energy_data' AND xtype='U')
    BEGIN
      CREATE TABLE solar_energy_data (
        id INT IDENTITY(1,1) PRIMARY KEY,
        gmail NVARCHAR(255) NOT NULL,
        entry_date DATE NOT NULL,
        month NVARCHAR(50) NOT NULL,
        year NVARCHAR(10) NOT NULL,
        company_unit NVARCHAR(50) NOT NULL,
        date DATE NOT NULL,
        inverter1 NUMERIC(18,4) NOT NULL DEFAULT 0,
        inverter2 NUMERIC(18,4) NOT NULL DEFAULT 0,
        inverter3 NUMERIC(18,4) NOT NULL DEFAULT 0,
        inverter4 NUMERIC(18,4) NOT NULL DEFAULT 0,
        old_total NUMERIC(18,4) NOT NULL DEFAULT 0,
        new_solar_inverter NUMERIC(18,4) NOT NULL DEFAULT 0,
        total_generated NUMERIC(18,4) NOT NULL DEFAULT 0,
        unit_type NVARCHAR(50) NOT NULL DEFAULT 'Kwh',
        remark NVARCHAR(500),
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END

    -- Add indexes for better performance
    IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_EmissionRecords_EntryDate' AND object_id = OBJECT_ID('EmissionRecords_scope_1_2'))
    BEGIN
        CREATE INDEX IX_EmissionRecords_EntryDate ON EmissionRecords_scope_1_2(entry_date);
    END

    IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_SolarEnergyData_EntryDate' AND object_id = OBJECT_ID('solar_energy_data'))
    BEGIN
        CREATE INDEX IX_SolarEnergyData_EntryDate ON solar_energy_data(entry_date);
    END

    -- Create Users table for authentication and role management
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='Users' AND xtype='U')
    BEGIN
        CREATE TABLE Users (
            id INT IDENTITY(1,1) PRIMARY KEY,
            Role NVARCHAR(50) NOT NULL,
            Username NVARCHAR(255) NOT NULL UNIQUE,
            Password NVARCHAR(255) NOT NULL,
            company_unit NVARCHAR(50) NOT NULL,
            created_at DATETIME DEFAULT GETDATE(),
            updated_at DATETIME DEFAULT GETDATE()
        );
        
        -- Insert default admin user if no users exist
        INSERT INTO Users (Role, Username, Password, company_unit)
        VALUES ('Admin', 'admin@rmxjoss.com', 'admin123', 'Head Office');
    END

    -- Ensure employees_commute_emission table exists as required by the commute page
    IF NOT EXISTS (
        SELECT * FROM INFORMATION_SCHEMA.TABLES
        WHERE TABLE_NAME = 'employees_commute_emission'
    )
    BEGIN
        CREATE TABLE employees_commute_emission (
            EMPCODE VARCHAR(20) NOT NULL,
            EMPNAME VARCHAR(100) NOT NULL,
            ADDRESS VARCHAR(200) NULL,
            DISTANCE DECIMAL(10,2) NOT NULL,
            VEHICLE VARCHAR(50) NULL,
            WORKUNIT VARCHAR(50) NULL,
            FUELTYPE VARCHAR(50) NULL,
            MONTH TINYINT NOT NULL,
            YEAR SMALLINT NOT NULL,
            PRESENTDAYS INT NOT NULL,
            FACTOR DECIMAL(18,6) NOT NULL,
            TOTAL_EMISSION DECIMAL(18,4) NOT NULL,
            PRIMARY KEY (EMPCODE, YEAR, MONTH)
        );
    END
    ELSE
    BEGIN
        -- Drop UNIT column if it exists
        IF EXISTS (
            SELECT * FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME = 'employees_commute_emission' AND COLUMN_NAME = 'UNIT'
        )
        BEGIN
            ALTER TABLE employees_commute_emission DROP COLUMN UNIT;
        END
    END
    
    -- Add Emission_Name column to existing employees_commute_emission table if it doesn't exist
    IF EXISTS (
        SELECT * FROM INFORMATION_SCHEMA.TABLES
        WHERE TABLE_NAME = 'employees_commute_emission'
    )
    AND NOT EXISTS (
        SELECT * FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_NAME = 'employees_commute_emission' AND COLUMN_NAME = 'Emission_Name'
    )
    BEGIN
        ALTER TABLE employees_commute_emission ADD Emission_Name NVARCHAR(100) NOT NULL DEFAULT 'Employee Commute';
    END
    
    -- Ensure ProductionData table exists as required by the production page
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='ProductionData' AND xtype='U')
    BEGIN
      CREATE TABLE ProductionData (
        record_id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255) NOT NULL,
        entry_date DATE NOT NULL,
        month NVARCHAR(50) NOT NULL,
        year NVARCHAR(10) NOT NULL,
        unit NVARCHAR(50) NOT NULL,
        num_pieces INT NOT NULL,
        prod_unit NVARCHAR(50) NOT NULL,
        value NUMERIC(18,4) NOT NULL,
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END

    -- Add index for ProductionData
    IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_ProductionData_EntryDate' AND object_id = OBJECT_ID('ProductionData'))
    BEGIN
        CREATE INDEX IX_ProductionData_EntryDate ON ProductionData(entry_date);
    END
    
    -- Ensure purchase_good_and_service table exists as required by the purchase goods and services page
    IF NOT EXISTS (
        SELECT * FROM INFORMATION_SCHEMA.TABLES
        WHERE TABLE_NAME = 'purchase_good_and_service'
    )
    BEGIN
        CREATE TABLE purchase_good_and_service (
            company_unit NVARCHAR(50) NOT NULL,
            Month NVARCHAR(50) NOT NULL,
            Year NVARCHAR(10) NOT NULL,
            ItemName NVARCHAR(255) NOT NULL,
            Emission_Name NVARCHAR(100) NOT NULL,
            Sub_Emission_Name NVARCHAR(100) NOT NULL,
            Emission_Type NVARCHAR(100) NOT NULL,
            Unit NVARCHAR(50) NOT NULL,
            QTY NUMERIC(18,4) NOT NULL,
            Factor NUMERIC(18,6) NOT NULL,
            total NUMERIC(18,4) NOT NULL,
            created_at DATETIME DEFAULT GETDATE(),
            updated_at DATETIME DEFAULT GETDATE()
        );
    END

    -- Add index for purchase_good_and_service
    IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_purchase_good_and_service_company_unit' AND object_id = OBJECT_ID('purchase_good_and_service'))
    BEGIN
        CREATE INDEX IX_purchase_good_and_service_company_unit ON purchase_good_and_service(company_unit, Month, Year);
    END

    -- Add Emission_Name column to existing purchase_good_and_service table if it doesn't exist
    IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'purchase_good_and_service')
    AND NOT EXISTS (SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'purchase_good_and_service' AND COLUMN_NAME = 'Emission_Name')
    BEGIN
        ALTER TABLE purchase_good_and_service ADD Emission_Name NVARCHAR(100) NOT NULL DEFAULT 'Purchase Goods and Services';
    END

    -- Finally: select from the already-created view (no view creation/modification here)
    SELECT 
      [email],
      [entry_date],
      [month],
      [year],
      [company_unit],
      [emission_category],
      [emission_name],
      [emission_type],
      [sub_emission_name],
      [factor],
      [value],
      [total],
      [remarks],
      [document]
    FROM [dbo].[EmissionRecords];
"""

    try:
        cur = conn.cursor()
        cur.execute(create_sql)
        conn.commit()
        logging.info("DB initialized successfully")
    except Exception as e:
        logging.error(f"DB init error: {str(e)}")
        messagebox.showerror("Database Error", f"Failed to initialize database: {str(e)}")
    finally:
        conn.close()

def save_emission_records():
    conn = get_db_connection()
    if not conn:
        return
    try:
        cur = conn.cursor()
        insert_sql = """
        INSERT INTO EmissionRecords_scope_1_2
          (email, entry_date, month, year, company_unit, emission_category,
           emission_name, emission_type, sub_emission_name, factor, value, total, remarks, document)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
        """
        for r in emission_records:
            try:
                # Convert date string to proper format
                entry_date = datetime.strptime(r[1], "%Y-%m-%d").strftime("%Y-%m-%d")
                params = (
                    r[0], entry_date, r[2], r[3], r[4], r[5],
                    r[6], r[7], r[8], float(r[9]), float(r[10]),
                    float(r[11]), r[12] or "", r[13]
                )
                cur.execute(insert_sql, params)
            except Exception as e:
                logging.error(f"Error inserting record: {str(e)}")
                continue
        conn.commit()
        logging.info("Records saved successfully")
        # Invalidate cache after save
        global _last_load_time
        _last_load_time = 0
    except Exception as e:
        logging.error(f"Save records error: {str(e)}")
        messagebox.showerror("Database Error", f"Failed to save records: {str(e)}")
    finally:
        if conn:
            conn.close()

def load_emission_records(force_refresh=False):
    global emission_records, record_id_counter, _last_load_time
    import time
    
    current_time = time.time()
    
    # Use cached data if available and not expired
    if not force_refresh and emission_records and (current_time - _last_load_time) < _cache_duration:
        return
    
    conn = get_db_connection()
    if not conn:
        return
    
    try:
        cur = conn.cursor()
        cur.execute("""
        SELECT email, entry_date, month, year, company_unit, emission_category,
               emission_name, emission_type, sub_emission_name, factor, value, total, remarks, document
        FROM EmissionRecords
        ORDER BY entry_date DESC, year DESC;
        """
        )
        rows = cur.fetchall()
        emission_records.clear()
        for row in rows:
            try:
                emission_records.append((
                    row[0],
                    row[1].strftime("%Y-%m-%d") if hasattr(row[1], 'strftime') and row[1] else (str(row[1]) if row[1] is not None else ''),
                    row[2], row[3], row[4], row[5],
                    row[6], row[7], row[8],
                    str(row[9]) if row[9] is not None else '',
                    str(row[10]) if row[10] is not None else '',
                    str(row[11]) if row[11] is not None else '',
                    row[12] or "",
                    row[13] if len(row) > 13 else ""
                ))
            except Exception as e:
                logging.error(f"Error processing record: {str(e)}")
                continue
        # No RecordID now; nothing to advance

        _last_load_time = current_time
        logging.info("Records loaded successfully")
    except Exception as e:
        logging.error(f"Load records error: {str(e)}")
        messagebox.showerror("Database Error", f"Failed to load records: {str(e)}")
    finally:
        if conn:
            conn.close()

def load_emission_records_async(callback=None):
    """Load emission records asynchronously to avoid blocking UI."""
    import threading
    
    def _load_async():
        try:
            load_emission_records()
            if callback:
                # Schedule callback on main thread
                import tkinter as tk
                tk._default_root.after(0, callback)
        except Exception as e:
            logging.error(f"Async load error: {str(e)}")
    
    thread = threading.Thread(target=_load_async, daemon=True)
    thread.start()
def ensure_water_waste_table_exists():
    """
    Ensure the WaterWasteRecords table exists (SQL Server syntax).
    """
    create_sql = """
    IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[WaterWasteRecords]') AND type in (N'U'))
    BEGIN
      CREATE TABLE [dbo].[WaterWasteRecords](
        id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255),
        entry_date DATETIME,
        month NVARCHAR(10),
        year NVARCHAR(10),
        company_unit NVARCHAR(255),
        category NVARCHAR(255),
        name NVARCHAR(255),
        type NVARCHAR(255),
        sub_type NVARCHAR(255),
        unit NVARCHAR(50),
        value NUMERIC(18,4) NOT NULL,
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END
    """
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    cur.execute(create_sql)
    conn.commit()
    cur.close()
    conn.close()

def save_water_waste_rows(rows):
    """
    rows: list of dicts with keys:
      email, entry_date (datetime), month, year, company_unit, category, name, type, sub_type, unit, value (float), document
    """
    ensure_water_waste_table_exists()
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()

    insert_sql = """
    INSERT INTO dbo.WaterWasteRecords
    (email, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, GETDATE(), GETDATE());
    """

    for r in rows:
        cur.execute(insert_sql, (
            r.get("email"),
            r.get("entry_date"),
            r.get("month"),
            r.get("year"),
            r.get("company_unit"),
            r.get("category"),
            r.get("name"),
            r.get("type"),
            r.get("sub_type"),
            r.get("unit"),
            r.get("value"),
            r.get("document")
        ))
    conn.commit()
    cur.close()
    conn.close()

# ---------------- Document Management ----------------
class DocumentManagementSystem:
    BASE_DIR = system_config["document_base"]

    @staticmethod
    def generate_unique_code(unit_name, upload_date, emission_name, emission_type):
        dt = datetime.strptime(upload_date, "%Y-%m-%d")
        return f"{unit_name}_{dt.strftime('%d_%m_%Y')}_{emission_name}_{emission_type}"

    @staticmethod
    def get_storage_path(unit_name, upload_date):
        dt = datetime.strptime(upload_date, "%Y-%m-%d")
        folder_path = os.path.join(
            DocumentManagementSystem.BASE_DIR,
            unit_name,
            dt.strftime("%Y"),
            dt.strftime("%m_%B")
        )
        os.makedirs(folder_path, exist_ok=True)
        return folder_path

    @staticmethod
    def save_document(fp, unit_name, upload_date, emission_name, emission_type, uploader, role):
        code = DocumentManagementSystem.generate_unique_code(unit_name, upload_date, emission_name, emission_type)
        folder = DocumentManagementSystem.get_storage_path(unit_name, upload_date)
        ext = os.path.splitext(fp)[1]
        dest = os.path.join(folder, f"{code}{ext}")
        version = 1
        final = dest
        while os.path.exists(final):
            version += 1
            final = os.path.join(folder, f"{code}_v{version}{ext}")
        shutil.copy(fp, final)
        meta = {
            "unique_code": code,
            "file_path": final,
            "upload_date_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "uploader": uploader,
            "role": role,
            "unit_name": unit_name,
            "upload_date": upload_date,
            "emission_name": emission_name,
            "emission_type": emission_type,
            "file_status": "Stored Locally",
            "version": version
        }
        document_logs.append(meta)
        logging.info("Doc saved: " + json.dumps(meta, indent=4))
        return meta

def upload_document(var, unit, date_str, name, etype, uploader):
    fp = filedialog.askopenfilename(
        filetypes=[
            ("All files","*.*"),
            ("PDF","*.pdf"),
            ("Excel","*.xlsx;*.xls"),
            ("Images","*.png;*.jpg;*.jpeg")
        ],
        title="Select document"
    )
    if not fp:
        return
    role = "Admin" if get_user_role(uploader) == "Admin" else "User"
    meta = DocumentManagementSystem.save_document(fp, unit, date_str, name, etype, uploader, role)
    var.set(meta["file_path"])
    messagebox.showinfo("File Saved", f"Saved to:\n{meta['file_path']}")

# ---------------- Numeric Entry ----------------
class NumericEntry(tk.Entry):
    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        vcmd = (self.register(self._val), '%P')
        self.config(validate="key", validatecommand=vcmd)
    def _val(self, P):
        if P=="":
            self.config(bg="white")
            return True
        try:
            float(P)
            self.config(bg="white")
            return True
        except:
            self.config(bg="#ffcccc")
            return False

# ---------------- Hover & Focus ----------------
def add_hover(w, nbg, hbg):
    w.bind("<Enter>", lambda e: w.config(bg=hbg))
    w.bind("<Leave>", lambda e: w.config(bg=nbg))

def add_focus_effect(entry, nbg="white", fbg="#e0f7fa"):
    entry.bind("<FocusIn>", lambda e: entry.config(bg=fbg))
    entry.bind("<FocusOut>", lambda e: entry.config(bg=nbg))

# ---------------- Scrollable Frame ----------------
class ScrollableFrame(ttk.Frame):
    def __init__(self, container, *a, **k):
        super().__init__(container, *a, **k)
        canvas = tk.Canvas(self, bg=BACKGROUND_COLOR, highlightthickness=0)
        vsb = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.scrollable_frame = tk.Frame(canvas, bg=BACKGROUND_COLOR)
        self.scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=self.scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

# ---------------- Card Utility ----------------
def create_card(parent, pady=15, padx=20, fill="x"):
    shadow = tk.Frame(parent, bg=SHADOW_COLOR)
    shadow.pack(pady=pady, padx=padx, fill=fill)
    card = tk.Frame(shadow, bg=CARD_COLOR)
    card.pack(padx=3, pady=3, fill=fill)
    return card

# ---------------- AdminPage ----------------
class AdminPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        tk.Label(self, text="Admin Panel", font=(FONT_FAMILY,24,"bold"), bg=BACKGROUND_COLOR, fg=TEXT_COLOR).pack(pady=10)
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=10)
        self.tab_company = tk.Frame(nb, bg=BACKGROUND_COLOR)
        nb.add(self.tab_company, text="Company Setup")
        self.build_company(self.tab_company)
        self.tab_role = tk.Frame(nb, bg=BACKGROUND_COLOR)
        nb.add(self.tab_role, text="Roles & Users")
        self.build_roles(self.tab_role)
        self.tab_db = tk.Frame(nb, bg=BACKGROUND_COLOR)
        nb.add(self.tab_db, text="DB Connection")
        self.build_db(self.tab_db)
        self.tab_master = tk.Frame(nb, bg=BACKGROUND_COLOR)
        nb.add(self.tab_master, text="Emission Master Data")
        self.build_master_data(self.tab_master)
        btn_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=10)
        tk.Button(btn_frame, text="Save Settings", command=self.save_settings,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), padx=15, pady=8).pack(side="left", padx=10)
        tk.Button(btn_frame, text="Back to Home", command=lambda: controller.show_frame("HomePage"),
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), padx=15, pady=8).pack(side="left", padx=10)

    def build_company(self, p):
        card = create_card(p)
        tk.Label(card, text="Company Name:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=0, column=0, padx=10, pady=10, sticky="e")
        self.company_name_var = tk.StringVar(value=system_config["company_name"])
        tk.Entry(card, textvariable=self.company_name_var, width=30).grid(row=0, column=1, padx=10, pady=10)

    def build_roles(self, p):
        top = tk.Frame(p, bg=BACKGROUND_COLOR)
        top.pack(pady=10)
        tk.Label(top, text="Add User Account", bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,16,"bold")).pack()
        card = create_card(p)
        frm = tk.Frame(card, bg=CARD_COLOR)
        frm.pack(pady=5)
        
        # First row
        tk.Label(frm, text="Role:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=0, column=0, padx=5)
        self.new_role_var = tk.StringVar(value="Manager")
        ttk.Combobox(frm, textvariable=self.new_role_var, values=["Admin","Manager","Employee"], state="readonly", width=10).grid(row=0, column=1, padx=5)
        
        tk.Label(frm, text="Email:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=0, column=2, padx=5)
        self.new_email_var = tk.StringVar()
        tk.Entry(frm, textvariable=self.new_email_var, width=25).grid(row=0, column=3, padx=5)
        
        tk.Label(frm, text="Password:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=0, column=4, padx=5)
        self.new_pass_var = tk.StringVar()
        tk.Entry(frm, textvariable=self.new_pass_var, width=20, show="*").grid(row=0, column=5, padx=5)
        
        # Second row
        tk.Label(frm, text="Company Unit:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=1, column=0, padx=5)
        self.new_company_unit_var = tk.StringVar()
        tk.Entry(frm, textvariable=self.new_company_unit_var, width=25).grid(row=1, column=1, padx=5)
        
        tk.Button(frm, text="Add", command=self.add_user, bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).grid(row=1, column=2, padx=5)
        
        table_card = create_card(p)
        tk.Label(table_card, text="Current Users", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,14,"bold")).pack(pady=5)
        self.users_tree = ttk.Treeview(table_card, columns=("Role","Email","Password","Company Unit"), show="headings", height=5)
        for c in ("Role", "Email", "Password", "Company Unit"):
            self.users_tree.heading(c, text=c)
            self.users_tree.column(c, width=150, anchor="center")
        self.users_tree.pack(padx=10, pady=5, fill="x")
        af = tk.Frame(table_card, bg=CARD_COLOR)
        af.pack(pady=5)
        tk.Button(af, text="Edit", command=self.edit_user, bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).pack(side="left", padx=10)
        tk.Button(af, text="Delete", command=self.delete_user, bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).pack(side="left", padx=10)
        self.refresh_users_table()

    def add_user(self):
        role, email, pwd = self.new_role_var.get(), self.new_email_var.get().strip(), self.new_pass_var.get().strip()
        company_unit = self.new_company_unit_var.get().strip()
        
        if not email or not pwd or not company_unit:
            messagebox.showerror("Error", "Enter email, password, and company unit.")
            return
            
        try:
            conn = get_db_connection()
            if not conn:
                messagebox.showerror("Error", "Database connection failed.")
                return
                
            cursor = conn.cursor()
            # Check if user already exists
            cursor.execute("SELECT Username FROM Users WHERE Username = ?", (email,))
            if cursor.fetchone():
                messagebox.showerror("Error", "User with this email already exists.")
                cursor.close()
                conn.close()
                return
                
            # Insert new user
            cursor.execute("INSERT INTO Users (Role, Username, Password, company_unit) VALUES (?, ?, ?, ?)",
                          (role, email, pwd, company_unit))
            conn.commit()
            cursor.close()
            conn.close()
            
            messagebox.showinfo("Success", "User added successfully.")
            self.new_email_var.set("")
            self.new_pass_var.set("")
            self.new_company_unit_var.set("")
            self.refresh_users_table()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to add user: {str(e)}")
            logging.error(f"Error adding user: {str(e)}")

    def refresh_users_table(self):
        for item in self.users_tree.get_children():
            self.users_tree.delete(item)
            
        try:
            conn = get_db_connection()
            if not conn:
                messagebox.showerror("Error", "Database connection failed.")
                return
                
            cursor = conn.cursor()
            cursor.execute("SELECT Role, Username, Password, company_unit FROM Users ORDER BY Role, Username")
            users = cursor.fetchall()
            cursor.close()
            conn.close()
            
            for i, user in enumerate(users):
                self.users_tree.insert("", "end", iid=str(i), values=user)
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load users: {str(e)}")
            logging.error(f"Error loading users: {str(e)}")

    def delete_user(self):
        sel = self.users_tree.selection()
        if not sel:
            messagebox.showerror("Error", "No user selected.")
            return
            
        # Get user data from selected row
        item = self.users_tree.item(sel[0])
        user_data = item['values']
        username = user_data[1]  # Username is at index 1
        
        if messagebox.askyesno("Confirm Delete", f"Are you sure you want to delete user {username}?"):
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("Error", "Database connection failed.")
                    return
                    
                cursor = conn.cursor()
                cursor.execute("DELETE FROM Users WHERE Username = ?", (username,))
                conn.commit()
                cursor.close()
                conn.close()
                
                messagebox.showinfo("Success", "User deleted successfully.")
                self.refresh_users_table()
                
            except Exception as e:
                messagebox.showerror("Error", f"Failed to delete user: {str(e)}")
                logging.error(f"Error deleting user: {str(e)}")

    def edit_user(self):
        sel = self.users_tree.selection()
        if not sel:
            messagebox.showerror("Error", "No user selected.")
            return
            
        # Get user data from selected row
        item = self.users_tree.item(sel[0])
        user_data = item['values']
        current_role, current_username, current_password, current_company_unit = user_data
        
        ew = tk.Toplevel(self)
        ew.title("Edit User")
        ew.geometry("400x300")
        
        tk.Label(ew, text="Role:").grid(row=0, column=0, padx=5, pady=5)
        rv = tk.StringVar(value=current_role)
        ttk.Combobox(ew, textvariable=rv, values=["Admin", "Manager", "Employee"], state="readonly", width=10).grid(row=0, column=1, padx=5, pady=5)
        
        tk.Label(ew, text="Email:").grid(row=1, column=0, padx=5, pady=5)
        ev = tk.StringVar(value=current_username)
        tk.Entry(ew, textvariable=ev, width=25).grid(row=1, column=1, padx=5, pady=5)
        
        tk.Label(ew, text="Password:").grid(row=2, column=0, padx=5, pady=5)
        pv = tk.StringVar(value=current_password)
        tk.Entry(ew, textvariable=pv, width=25).grid(row=2, column=1, padx=5, pady=5)
        
        tk.Label(ew, text="Company Unit:").grid(row=3, column=0, padx=5, pady=5)
        cv = tk.StringVar(value=current_company_unit)
        tk.Entry(ew, textvariable=cv, width=25).grid(row=3, column=1, padx=5, pady=5)
        
        def save_edit():
            nr, ne, npw, nc = rv.get(), ev.get().strip(), pv.get().strip(), cv.get().strip()
            if not ne or not npw or not nc:
                messagebox.showerror("Error", "All fields are required.")
                return
                
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("Error", "Database connection failed.")
                    return
                    
                cursor = conn.cursor()
                # Check if new email already exists (excluding current user)
                cursor.execute("SELECT Username FROM Users WHERE Username = ? AND Username != ?", (ne, current_username))
                if cursor.fetchone():
                    messagebox.showerror("Error", "User with this email already exists.")
                    cursor.close()
                    conn.close()
                    return
                    
                # Update user
                cursor.execute("UPDATE Users SET Role = ?, Username = ?, Password = ?, company_unit = ? WHERE Username = ?",
                              (nr, ne, npw, nc, current_username))
                conn.commit()
                cursor.close()
                conn.close()
                
                messagebox.showinfo("Success", "User updated successfully.")
                self.refresh_users_table()
                ew.destroy()
                
            except Exception as e:
                messagebox.showerror("Error", f"Failed to update user: {str(e)}")
                logging.error(f"Error updating user: {str(e)}")
                
        tk.Button(ew, text="Save", command=save_edit, bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).grid(row=4, column=0, columnspan=2, pady=10)

    def build_db(self, p):
        card = create_card(p)
        tk.Label(card, text="MSSQL Connection", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,14,"bold")).grid(row=0, column=0, columnspan=2, pady=10)
        labels = ["Server:", "Database:", "User:", "Password:"]
        vars   = ["server","database","user","password"]
        for i, lbl in enumerate(labels, start=1):
            tk.Label(card, text=f"MSSQL - {lbl}", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12)).grid(row=i, column=0, padx=10, pady=5, sticky="e")
            var = tk.StringVar(value=system_config["database"]["mssql"].get(vars[i-1], ""))
            setattr(self, f"mssql_{vars[i-1]}_var", var)
            show = "" if vars[i-1]!="password" else "*"
            tk.Entry(card, textvariable=var, width=30, show=show).grid(row=i, column=1, padx=10, pady=5, sticky="w")

    def save_settings(self):
        if self.controller.user_role != "Admin":
            messagebox.showerror("Denied", "Only admin may update.")
            return
        system_config["company_name"] = self.company_name_var.get().strip()
        system_config["database"]["mssql"] = {
            "server": self.mssql_server_var.get().strip(),
            "database": self.mssql_database_var.get().strip(),
            "user": self.mssql_user_var.get().strip(),
            "password": self.mssql_password_var.get().strip()
        }
        save_config()
        messagebox.showinfo("Saved", "Settings updated.")

    def build_master_data(self, p):
        """Build the emission master data management tab"""
        # Add new record section
        add_card = create_card(p)
        tk.Label(add_card, text="Add New Emission Factor", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,14,"bold")).pack(pady=5)
        
        # --- Horizontal form layout ---
        form_frame = tk.Frame(add_card, bg=CARD_COLOR)
        form_frame.pack(padx=10, pady=10, fill="x")
        
        labels = ["Emission Category:", "Emission Name:", "Sub Emission Name:", "Emission Type:", "Unit:", "Factor:"]
        self.master_vars = {}
        
        # Place labels in a row
        for i, label in enumerate(labels):
            tk.Label(form_frame, text=label, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=0, column=i, padx=5, pady=2, sticky="w")
        # Place entries in a row below labels
        for i, label in enumerate(labels):
            var = tk.StringVar()
            self.master_vars[label] = var
            if label == "Factor:":
                entry = NumericEntry(form_frame, textvariable=var, width=12)
            else:
                entry = tk.Entry(form_frame, textvariable=var, width=12)
            entry.grid(row=1, column=i, padx=5, pady=2, sticky="w")
            add_focus_effect(entry)
        
        # Add and Clear buttons (keep horizontal for compactness)
        btn_frame = tk.Frame(add_card, bg=CARD_COLOR)
        btn_frame.pack(pady=10)
        tk.Button(btn_frame, text="Add Record", command=self.add_master_record, 
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Clear Form", command=self.clear_master_form, 
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5).pack(side="left", padx=5)
        
        # Table section
        table_card = create_card(p)
        tk.Label(table_card, text="Emission Master Data", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,14,"bold")).pack(pady=5)
        
        # Table and vertical button layout
        table_buttons_frame = tk.Frame(table_card, bg=CARD_COLOR)
        table_buttons_frame.pack(fill="both", expand=True)
        
        # Treeview for displaying data (no ID column)
        columns = ("Emission_Category", "Emission_Name", "Sub_Emission_Name", "Emission_Type", "Unit", "Factor")
        self.master_tree = ttk.Treeview(table_buttons_frame, columns=columns, show="headings", height=17)
        column_widths = [120, 120, 120, 100, 80, 80]
        for i, col in enumerate(columns):
            self.master_tree.heading(col, text=col)
            self.master_tree.column(col, width=column_widths[i], anchor="center")
        scrollbar = ttk.Scrollbar(table_buttons_frame, orient="vertical", command=self.master_tree.yview)
        self.master_tree.configure(yscrollcommand=scrollbar.set)
        self.master_tree.pack(side="left", fill="both", expand=True, padx=10, pady=5)
        scrollbar.pack(side="left", fill="y")
        
        # --- Vertical action buttons ---
        action_frame = tk.Frame(table_buttons_frame, bg=CARD_COLOR)
        action_frame.pack(side="left", padx=10, pady=5, fill="y")
        tk.Button(action_frame, text="Refresh", command=self.refresh_master_table, 
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5, width=16).pack(pady=4)
        tk.Button(action_frame, text="Edit", command=self.edit_master_record, 
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5, width=16).pack(pady=4)
        tk.Button(action_frame, text="Delete", command=self.delete_master_record, 
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5, width=16).pack(pady=4)
        tk.Button(action_frame, text="Export to Excel", command=self.export_master_to_excel, 
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5, width=16).pack(pady=4)
        
        # Bind double-click event
        self.master_tree.bind("<Double-1>", self.on_master_treeview_double_click)
        
        # Load initial data
        self.refresh_master_table()

    def add_master_record(self):
        """Add a new emission master record"""
        try:
            # Get values from form
            emission_category = self.master_vars["Emission Category:"].get().strip()
            emission_name = self.master_vars["Emission Name:"].get().strip()
            sub_emission_name = self.master_vars["Sub Emission Name:"].get().strip()
            emission_type = self.master_vars["Emission Type:"].get().strip()
            unit = self.master_vars["Unit:"].get().strip()
            factor_str = self.master_vars["Factor:"].get().strip()
            
            # Validation
            if not all([emission_category, emission_name, emission_type, unit, factor_str]):
                messagebox.showerror("Error", "Please fill all required fields.")
                return
            
            try:
                factor = float(factor_str)
            except ValueError:
                messagebox.showerror("Error", "Factor must be a valid number.")
                return
            
            # Insert into database
            conn = get_db_connection()
            cursor = conn.cursor()
            
            cursor.execute("""
                INSERT INTO emission_master_data 
                (Emission_Category, Emission_Name, Sub_Emission_Name, Emission_Type, Unit, Factor)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (emission_category, emission_name, sub_emission_name, emission_type, unit, factor))
            
            conn.commit()
            messagebox.showinfo("Success", "Emission master record added successfully.")
            
            # Clear form and refresh table
            self.clear_master_form()
            self.refresh_master_table()
            
        except Exception as e:
            logging.error(f"Error adding master record: {str(e)}")
            messagebox.showerror("Error", f"Failed to add record: {str(e)}")

    def clear_master_form(self):
        """Clear the master data form"""
        for var in self.master_vars.values():
            var.set("")

    def refresh_master_table(self):
        """Refresh the master data table"""
        try:
            # Clear existing items
            for item in self.master_tree.get_children():
                self.master_tree.delete(item)
            
            # Load data from database (no ID column)
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT Emission_Category, Emission_Name, Sub_Emission_Name, 
                       Emission_Type, Unit, Factor
                FROM emission_master_data
                ORDER BY Emission_Category, Emission_Name, Emission_Type
            """)
            rows = cursor.fetchall()
            # Insert cleaned data into treeview
            for row in rows:
                clean_row = []
                for item in row:
                    if isinstance(item, tuple) and len(item) == 1:
                        item = item[0]
                    if isinstance(item, str):
                        item = item.strip("' ")
                    clean_row.append(str(item))
                self.master_tree.insert("", "end", values=clean_row)
        except Exception as e:
            logging.error(f"Error refreshing master table: {str(e)}")
            messagebox.showerror("Error", f"Failed to load data: {str(e)}")

    def on_master_treeview_double_click(self, event):
        """Handle double-click on master data table"""
        selection = self.master_tree.selection()
        if selection:
            self.edit_master_record()

    def edit_master_record(self):
        """Edit selected master record (no ID, use all fields except Factor as key)"""
        selection = self.master_tree.selection()
        if not selection:
            messagebox.showerror("Error", "Please select a record to edit.")
            return
        # Get selected record data
        item = self.master_tree.item(selection[0])
        values = item['values']
        # Create edit dialog
        self.edit_master_dialog = EditMasterDialog(self, values)
        self.edit_master_dialog.grab_set()  # Make dialog modal

    def delete_master_record(self):
        """Delete selected master record (use original values for WHERE clause)"""
        selection = self.master_tree.selection()
        if not selection:
            messagebox.showerror("Error", "Please select a record to delete.")
            return
        # Confirm deletion
        result = messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this emission master record?")
        if not result:
            return
        try:
            # Get selected record data (original values as in the table)
            item = self.master_tree.item(selection[0])
            original_values = item['values']
            # Delete from database using all fields except Factor as key
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                DELETE FROM emission_master_data WHERE 
                    Emission_Category = ? AND Emission_Name = ? AND Sub_Emission_Name = ? AND 
                    Emission_Type = ? AND Unit = ?
            """, tuple(original_values[:5]))
            conn.commit()
            messagebox.showinfo("Success", "Record deleted successfully.")
            self.refresh_master_table()
        except Exception as e:
            logging.error(f"Error deleting master record: {str(e)}")
            messagebox.showerror("Error", f"Failed to delete record: {str(e)}")

    def export_master_to_excel(self):
        """Export master data to Excel (no ID column)"""
        try:
            # Get data from database
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT Emission_Category, Emission_Name, Sub_Emission_Name, 
                       Emission_Type, Unit, Factor
                FROM emission_master_data
                ORDER BY Emission_Category, Emission_Name, Emission_Type
            """)
            rows = cursor.fetchall()
            if not rows:
                messagebox.showwarning("No Data", "No data to export.")
                return
            columns = ["Emission_Category", "Emission_Name", "Sub_Emission_Name", "Emission_Type", "Unit", "Factor"]
            df = pd.DataFrame(rows, columns=columns)
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Save Emission Master Data"
            )
            if filename:
                df.to_excel(filename, index=False)
                messagebox.showinfo("Success", f"Data exported to {filename}")
        except Exception as e:
            logging.error(f"Error exporting master data: {str(e)}")
            messagebox.showerror("Error", f"Failed to export data: {str(e)}")

    def tkraise(self, above=None):
        if self.controller.user_role != "Admin":
            messagebox.showerror("Denied", "No permission.")
            self.controller.show_frame("HomePage")
            return
        self.refresh_users_table()
        super().tkraise(above)


# ---------- Water & Waste Water (redesigned UI + View Data) ----------
# ---------- WastewaterPage (full updated) ----------
import os
import shutil
import logging
import csv
import subprocess
from decimal import Decimal
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# UI theme
PRIMARY = "#ffffff"
ACCENT = "#2e7d32"
CARD_BG = "#ffffff"
PAGE_BG = "#f5f5f5"
FONT = ("Segoe UI", 10)
HEADER_FONT = ("Segoe UI", 12, "bold")

MONTH_NAMES = ["January","February","March","April","May","June","July","August","September","October","November","December"]

class WastewaterPage(tk.Frame):
    """
    Wastewater / Water & Waste Water page (full).
    - Emp: read-only in View tab (no edit/delete)
    - Manager/Admin: full edit/delete
    - Edit/Delete buttons positioned next to Export CSV (in filters row)
    - Entry Date displayed to the right of Year field in the Data Entry header
    """

    UNIT_OPTIONS = ["litre"]
    FIXED_COMPANIES = ["C-49","2B-4","C-91","B-37"]

    def __init__(self, parent, controller):
        super().__init__(parent, bg=PAGE_BG)
        self.controller = controller
        #self.upload_dir = os.path.join(os.getcwd(), "uploads", "water_waste")
        #os.makedirs(self.upload_dir, exist_ok=True)

        # Header bar
        header_bar = tk.Frame(self, bg=PRIMARY, height=48)
        header_bar.pack(fill="x", side="top")
        header_lbl = tk.Label(header_bar, text="Water and Waste Water - RMX JOSS Carbon Emission Tracking",
                              bg=PRIMARY, fg="black", font=HEADER_FONT, pady=10)
        header_lbl.pack(side="left", padx=12)

        # Notebook with tabs
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=12, pady=12)

        # ---------------- Data Entry Tab ----------------
        entry_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(entry_tab, text="Data Entry")

        card = tk.Frame(entry_tab, bg=CARD_BG, bd=1, relief="ridge")
        card.pack(fill="x", padx=10, pady=6)

        # Top controls row (Company, Month, Year, Entry Date at far right)
        tk.Label(card, text="Company / Unit:", bg=CARD_BG, font=FONT).grid(row=0, column=0, sticky="e", padx=8, pady=8)
        self.company_entry = ttk.Combobox(card, values=self.FIXED_COMPANIES, width=24, state="readonly")
        self.company_entry.grid(row=0, column=1, sticky="w", padx=8)
        cu = getattr(controller, "user_company_unit", "")
        if cu and cu.upper() in self.FIXED_COMPANIES:
            self.company_entry.set(cu.upper())
        else:
            self.company_entry.set(self.FIXED_COMPANIES[0])

        tk.Label(card, text="Month:", bg=CARD_BG, font=FONT).grid(row=0, column=2, sticky="e", padx=8)
        self.month_cb = ttk.Combobox(card, values=MONTH_NAMES, width=16, state="readonly")
        self.month_cb.grid(row=0, column=3, sticky="w", padx=8)
        self.month_cb.set(MONTH_NAMES[datetime.now().month - 1])

        tk.Label(card, text="Year:", bg=CARD_BG, font=FONT).grid(row=0, column=4, sticky="e", padx=8)
        years = [str(y) for y in range(datetime.now().year - 3, datetime.now().year + 3)]
        self.year_cb = ttk.Combobox(card, values=years, width=10, state="readonly")
        self.year_cb.grid(row=0, column=5, sticky="w", padx=8)
        self.year_cb.set(str(datetime.now().year))

        # ENTRY DATE placed to the right of Year field
        self.entry_date_label = tk.Label(card, text=f"Entry Date: {datetime.now().strftime('%Y-%m-%d')}", bg=CARD_BG, font=FONT)
        self.entry_date_label.grid(row=0, column=6, sticky="w", padx=12)

        # Scrollable form area for rows
        scroll_container = tk.Frame(entry_tab, bg=PAGE_BG)
        scroll_container.pack(fill="both", expand=True, padx=10, pady=(6,10))
        canvas = tk.Canvas(scroll_container, bg=PAGE_BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(scroll_container, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.form_inner = tk.Frame(canvas, bg=PAGE_BG)
        canvas.create_window((0,0), window=self.form_inner, anchor="nw")
        self.form_inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # Build form rows
        self.records = []
        r = 0
        sect_style = {"bg": PAGE_BG, "font": ("Segoe UI", 11, "bold")}
        tk.Label(self.form_inner, text="Water Extraction", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(8,6)); r+=1
        self._add_row(r, "Water Extraction", "Water Extraction", "Water Extraction", "Borewell"); r+=1
        self._add_row(r, "Water Extraction", "Water Extraction", "Water Extraction", "Water supply"); r+=1

        tk.Label(self.form_inner, text="Water Consumption - Production use", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(8,6)); r+=1
        self._add_row(r, "Water consumption", "Production use", "Washing", "Washing"); r+=1
        self._add_row(r, "Water consumption", "Production use", "Boiler", "Boiler"); r+=1
        self._add_row(r, "Water consumption", "Production use", "Total", "Total"); r+=1

        tk.Label(self.form_inner, text="Water Consumption - Domestic use", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(8,6)); r+=1
        self._add_row(r, "Water consumption", "Domestic use", "RO+Toilets", "RO+Toilets"); r+=1
        self._add_row(r, "Water consumption", "Domestic use", "Other Operations (Gardening, Cleaning, etc.)", "Other Operations"); r+=1
        self._add_row(r, "Water consumption", "Domestic use", "Total", "Total"); r+=1

        tk.Label(self.form_inner, text="Wastewater - ETP", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(8,6)); r+=1
        # NOTE: normalized ETP/STP rows
        self._add_row(r, "Wastewater", "ETP", "ETP", "Inlet"); r+=1
        self._add_row(r, "Wastewater", "ETP", "ETP", "Outlet"); r+=1
        tk.Label(self.form_inner, text="Wastewater - STP", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(8,6)); r+=1
        self._add_row(r, "Wastewater", "STP", "STP", "Inlet"); r+=1
        self._add_row(r, "Wastewater", "STP", "STP", "Outlet"); r+=1

        # Buttons under form
        btn_frame = tk.Frame(self.form_inner, bg=PAGE_BG)
        btn_frame.grid(row=r, column=0, columnspan=6, pady=14)
        tk.Button(btn_frame, text="Submit", bg=ACCENT, fg="white", width=12, command=self.submit_all).pack(side="left", padx=8)
        tk.Button(btn_frame, text="Clear", width=12, command=self.clear_all).pack(side="left", padx=8)
        tk.Button(btn_frame, text="Home", width=12, command=lambda: controller.show_frame("HomePage")).pack(side="left", padx=8)

        # ---------------- View Tab ----------------
        view_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(view_tab, text="View Data")

        filters = tk.Frame(view_tab, bg=PAGE_BG)
        filters.pack(fill="x", padx=10, pady=(10,4))
        tk.Label(filters, text="Company:", bg=PAGE_BG).grid(row=0, column=0, padx=6, sticky="e")
        self.view_company = ttk.Combobox(filters, values=self.FIXED_COMPANIES, width=20, state="readonly")
        self.view_company.grid(row=0, column=1, padx=6, sticky="w")
        self.view_company.set("")

        tk.Label(filters, text="Month:", bg=PAGE_BG).grid(row=0, column=2, padx=6, sticky="e")
        self.view_month = ttk.Combobox(filters, values=MONTH_NAMES + [""], width=18)
        self.view_month.grid(row=0, column=3, padx=6, sticky="w")
        self.view_month.set("")

        tk.Label(filters, text="Year:", bg=PAGE_BG).grid(row=0, column=4, padx=6, sticky="e")
        self.view_year = ttk.Combobox(filters, values=years + [""], width=10)
        self.view_year.grid(row=0, column=5, padx=6, sticky="w")
        self.view_year.set("")

        # Action buttons: Apply Filters, Export CSV, then Edit/Delete on the right side
        tk.Button(filters, text="Apply Filters", command=self.refresh_view).grid(row=0, column=6, padx=8)
        tk.Button(filters, text="Export CSV", command=self.export_csv).grid(row=0, column=7, padx=8)

        # Edit/Delete buttons placed immediately to the right of Export CSV
        self.btn_edit = tk.Button(filters, text="Edit Selected", command=self.edit_selected)
        self.btn_edit.grid(row=0, column=8, padx=8)
        self.btn_delete = tk.Button(filters, text="Delete Selected", command=self.delete_selected)
        self.btn_delete.grid(row=0, column=9, padx=8)

        # Treeview
        table_frame = tk.Frame(view_tab)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(6,10))
        cols = ("id","entry_date","month","year","company_unit","category","name","type","sub_type","unit","value","document","email")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")
        for c in cols:
            self.tree.heading(c, text=c.replace("_"," ").title())
            if c in ("id","month","year","unit","value"):
                self.tree.column(c, width=80, anchor="center")
            elif c in ("entry_date","company_unit","type"):
                self.tree.column(c, width=140, anchor="center")
            elif c == "document":
                self.tree.column(c, width=200, anchor="w")
            else:
                self.tree.column(c, width=160, anchor="w")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True, side="left")
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        # Initial role-based button state (will also be refreshed on refresh_view)
        self._apply_role_button_state()

        # Initial load
        self.refresh_view()

    # --------- form helpers ----------
    def _add_row(self, row_index, category, name, type_, sub_type , unit_default="litre"):
        lbl = tk.Label(self.form_inner, text=f"{sub_type}:", bg=PAGE_BG, width=30, anchor="e")
        lbl.grid(row=row_index, column=0, padx=6, pady=6)
                # put this instead of the Combobox
        unit_var = tk.StringVar(value=(unit_default if unit_default in self.UNIT_OPTIONS else self.UNIT_OPTIONS[0]))
        unit_entry = tk.Entry(self.form_inner, textvariable=unit_var, width=8, state="readonly")
        unit_entry.grid(row=row_index, column=1, padx=6, pady=6, sticky="w")
        # later when storing, keep the widget reference but now it's an Entry
        # change the stored key to still be "unit_widget" so submit_all stays unchanged
        val_entry = tk.Entry(self.form_inner, width=14)
        val_entry.grid(row=row_index, column=2, padx=6, pady=6)
        doc_var = tk.StringVar()
        doc_entry = tk.Entry(self.form_inner, textvariable=doc_var, width=48, state="readonly")
        doc_entry.grid(row=row_index, column=3, columnspan=2, padx=6, pady=6, sticky="w")
        up_btn = tk.Button(self.form_inner, text="Upload", command=lambda dv=doc_var: self._upload_file(dv))
        up_btn.grid(row=row_index, column=5, padx=6, pady=6)

        self.records.append({
            "category": category,
            "name": name,
            "type": type_,
            "sub_type": sub_type,
            "unit_widget": unit_entry,
            "value_widget": val_entry,
            "document_var": doc_var
        })

   # Replace the page-local _upload_file method with this:
     



# Replace existing _upload_file with this threaded version:
    def _upload_file(self, doc_var, unit_getter=None, name="Unknown", etype="Document"):
        """
        Threaded upload helper:
        - opens file dialog (main thread)
        - starts background thread to call DocumentManagementSystem.save_document (or copy)
        - updates doc_var and shows messages via self.after to avoid Tk thread issues
        """
        # Ask user for file path (this is modal and must remain on main thread)
        fp = filedialog.askopenfilename(
            filetypes=[
                ("All files","*.*"),
                ("PDF","*.pdf"),
                ("Excel","*.xlsx;*.xls"),
                ("Images","*.png;*.jpg;*.jpeg")
            ], title="Select document"
        )
        if not fp:
            return

        # show a small non-blocking uploading dialog
        uploading_win = Toplevel(self)
        uploading_win.title("Uploading")
        uploading_win.geometry("300x80")
        uploading_win.transient(self)      # keep above parent
        uploading_win.grab_set()          # optional: keep input to uploading dialog (remove if undesired)
        Label(uploading_win, text=f"Uploading {os.path.basename(fp)}...").pack(padx=12, pady=12)

        # determine some metadata (safe to compute on main thread)
        if callable(unit_getter):
            try:
                unit_name = unit_getter().strip()
            except Exception:
                unit_name = ""
        else:
            # fallback to currently selected company combobox if available
            unit_name = getattr(self, "company_entry", None)
            if hasattr(unit_name, "get"):
                unit_name = unit_name.get().strip()
            else:
                unit_name = ""

        # entry date / current date string (safe to get now)
        upload_date = getattr(self, "current_date_label", None)
        if upload_date and hasattr(upload_date, "cget"):
            upload_date_str = upload_date.cget("text")
        else:
            upload_date_str = datetime.now().strftime("%Y-%m-%d")

        uploader = getattr(self.controller, "email", "")
        role = "Admin" if getattr(self.controller, "user_role", "").lower() == "admin" else "User"

        # worker thread: do heavy I/O here
        def worker():
            try:
                # Call the heavy saving function (this is the part that was freezing UI earlier)
                meta = DocumentManagementSystem.save_document(fp, unit_name, upload_date_str, name, etype, uploader, role)
                saved_path = meta.get("file_path", "") if isinstance(meta, dict) else ""

                # schedule UI update on main thread
                def on_success():
                    try:
                        doc_var.set(saved_path or fp)
                        messagebox.showinfo("File Saved", f"Saved to:\n{saved_path or fp}")
                    finally:
                        try:
                            uploading_win.destroy()
                        except Exception:
                            pass

                self.after(0, on_success)

            except Exception as e:
                logging.exception("File upload/save failed")
                # schedule GUI error message
                def on_error():
                    try:
                        uploading_win.destroy()
                    except Exception:
                        pass
                    messagebox.showerror("Upload Error", f"Failed to save document: {e}")

                self.after(0, on_error)

        # start background thread
        th = threading.Thread(target=worker, daemon=True)
        th.start()




    def clear_all(self):
        for r in self.records:
            try:
                w = r["unit_widget"]
                w.config(state="normal")
                w.delete(0, tk.END)
                w.insert(0, self.UNIT_OPTIONS[0])
                w.config(state="readonly")
            except Exception:
              pass
            r["value_widget"].delete(0, tk.END)
            r["document_var"].set("")

    # --------- save with validation ----------
    def submit_all(self):
        email = getattr(self.controller, "email", "")
        if not email:
            messagebox.showwarning("Validation", "Your login email is not available.")
            return

        company_unit = self.company_entry.get().strip()
        if not company_unit or company_unit.upper() not in self.FIXED_COMPANIES:
            messagebox.showwarning("Validation", f"Company must be one of: {', '.join(self.FIXED_COMPANIES)}")
            return
        company_unit = company_unit.upper()

        month = self.month_cb.get().strip()
        if month not in MONTH_NAMES:
            messagebox.showwarning("Validation", "Please select a valid month.")
            return
        year = self.year_cb.get().strip()
        entry_date = datetime.now()

        rows_to_insert = []
        for r in self.records:
            val_text = r["value_widget"].get().strip()
            doc = r["document_var"].get().strip()
            unit = r["unit_widget"].get().strip()

            if val_text == "":
                continue

            # require document
            if not doc:
                messagebox.showerror("Validation Error", f"Document is required for {r['sub_type']}. Please upload.")
                return

            try:
                v = Decimal(val_text)
            except Exception:
                messagebox.showerror("Validation Error", f"Invalid numeric value for {r['sub_type']}: {val_text}")
                return

            if r["category"] == "Wastewater":
                db_category = "water and wastewater"
                db_name = "Wastewater"
                db_type = r["type"]
                db_sub_type = r["sub_type"]
            else:
                db_category = "water and wastewater" if r["category"].lower().startswith("water") else r["category"]
                db_name = r["name"]
                db_type = r["type"]
                db_sub_type = r["sub_type"]

            rows_to_insert.append({
                "email": email,
                "entry_date": entry_date,
                "month": month,
                "year": year,
                "company_unit": company_unit,
                "category": db_category,
                "name": db_name,
                "type": db_type,
                "sub_type": db_sub_type,
                "unit": unit,
                "value": float(v),
                "document": doc
            })

        if not rows_to_insert:
            messagebox.showinfo("Nothing to Save", "No values were entered.")
            return

        try:
            save_water_waste_rows(rows_to_insert)
            messagebox.showinfo("Saved", f"Saved {len(rows_to_insert)} records.")
            self.clear_all()
            self.refresh_view()
        except Exception as e:
            logging.exception("Error saving rows")
            messagebox.showerror("Save Error", str(e))

    # --------- View functions ----------
    def refresh_view(self):
        # Update role-based button state first (in case user role changed)
        self._apply_role_button_state()

        comp = self.view_company.get().strip()
        month = self.view_month.get().strip()
        year = self.view_year.get().strip()

        sql = "SELECT id, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document, email FROM dbo.WaterWasteRecords WHERE 1=1"
        params = []
        if comp:
            sql += " AND company_unit = ?"
            params.append(comp)
        if month:
            sql += " AND month = ?"
            params.append(month)
        if year:
            sql += " AND year = ?"
            params.append(year)
        sql += " ORDER BY entry_date DESC, id DESC"

        try:
            conn = get_db_connection()
            if not conn:
                messagebox.showerror("DB Error", "DB connection not available.")
                return
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close()
            conn.close()
        except Exception as e:
            logging.exception("Error fetching view data")
            messagebox.showerror("DB Error", str(e))
            return

        # populate tree
        for i in self.tree.get_children():
            self.tree.delete(i)
        for r in rows:
            vals = list(r)
            try:
                vals[1] = vals[1].strftime("%Y-%m-%d %H:%M:%S") if vals[1] else ""
            except Exception:
                vals[1] = str(vals[1])
            self.tree.insert("", "end", values=vals)

    def export_csv(self):
        if not self.tree.get_children():
            messagebox.showinfo("Export", "No data to export. Apply filters first.")
            return
        fp = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files","*.csv")])
        if not fp:
            return
        cols = ("id","entry_date","month","year","company_unit","category","name","type","sub_type","unit","value","document","email")
        try:
            with open(fp, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(cols)
                for iid in self.tree.get_children():
                    row = self.tree.item(iid)["values"]
                    writer.writerow(row)
            messagebox.showinfo("Exported", f"Exported {len(self.tree.get_children())} rows to {fp}")
        except Exception as e:
            logging.exception("Export error")
            messagebox.showerror("Export Error", str(e))

    def _on_tree_double_click(self, event):
        item_id = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not item_id:
            return
        values = self.tree.item(item_id, "values")
        try:
            doc_index = list(self.tree["columns"]).index("document")
        except ValueError:
            doc_index = None
        if doc_index is None:
            return
        clicked_col_index = int(col.replace("#", "")) - 1
        if clicked_col_index == doc_index:
            doc_path = values[doc_index]
            if doc_path:
                self._open_file(doc_path)
            else:
                messagebox.showinfo("No Document", "No document stored for this row.")

    def _open_file(self, path):
        try:
            if os.name == "nt":
                os.startfile(path)
            else:
                if shutil.which("xdg-open"):
                    subprocess.Popen(["xdg-open", path])
                elif shutil.which("open"):
                    subprocess.Popen(["open", path])
                else:
                    messagebox.showinfo("Open File", f"Cannot automatically open files on this OS. File path:\n{path}")
        except Exception as e:
            logging.exception("Error opening file")
            messagebox.showerror("Open Error", str(e))

    # --------- Edit/Delete helpers ----------
    def _selected_row(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Please select a row first.")
            return None
        item = sel[0]
        values = self.tree.item(item, "values")
        cols = list(self.tree["columns"])
        return {cols[i]: values[i] for i in range(len(cols))}

    def _user_is_allowed_modify(self):
        role = getattr(self.controller, "user_role", "") or ""
        role = role.strip().lower()
        # Only manager and admin can modify
        return role in ("admin", "manager")

    def edit_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to edit rows.")
            return
        row = self._selected_row()
        if not row:
            return
        self._open_edit_dialog(row)

    def delete_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to delete rows.")
            return
        row = self._selected_row()
        if not row:
            return
        if messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?"):
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                cur.execute("DELETE FROM dbo.WaterWasteRecords WHERE id = ?", (int(row["id"]),))
                conn.commit()
                cur.close()
                conn.close()
                messagebox.showinfo("Deleted", "Record deleted.")
                self.refresh_view()
            except Exception as e:
                logging.exception("Delete error")
                messagebox.showerror("Delete Error", str(e))

    def _open_edit_dialog(self, row):
        dlg = tk.Toplevel(self)
        dlg.title(f"Edit record #{row['id']}")
        dlg.transient(self)
        dlg.grab_set()

        tk.Label(dlg, text="Company / Unit:").grid(row=0, column=0, sticky="e", padx=6, pady=6)
        company_cb = ttk.Combobox(dlg, values=self.FIXED_COMPANIES, width=24, state="readonly")
        company_cb.grid(row=0, column=1, padx=6, pady=6)
        company_cb.set(row.get("company_unit", ""))

        tk.Label(dlg, text="Month:").grid(row=1, column=0, sticky="e", padx=6, pady=6)
        month_cb = ttk.Combobox(dlg, values=MONTH_NAMES, width=20, state="readonly")
        month_cb.grid(row=1, column=1, padx=6, pady=6)
        month_cb.set(row.get("month", ""))

        tk.Label(dlg, text="Year:").grid(row=2, column=0, sticky="e", padx=6, pady=6)
        year_entry = tk.Entry(dlg, width=12)
        year_entry.grid(row=2, column=1, padx=6, pady=6)
        year_entry.insert(0, row.get("year", ""))

        tk.Label(dlg, text="Type:").grid(row=3, column=0, sticky="e", padx=6, pady=6)
        type_entry = tk.Entry(dlg, width=20)
        type_entry.grid(row=3, column=1, padx=6, pady=6)
        type_entry.insert(0, row.get("type", ""))

        tk.Label(dlg, text="Sub Type:").grid(row=4, column=0, sticky="e", padx=6, pady=6)
        subtype_entry = tk.Entry(dlg, width=20)
        subtype_entry.grid(row=4, column=1, padx=6, pady=6)
        subtype_entry.insert(0, row.get("sub_type", ""))

        tk.Label(dlg, text="Unit:").grid(row=5, column=0, sticky="e", padx=6, pady=6)
        unit_cb = ttk.Combobox(dlg, values=self.UNIT_OPTIONS, width=12, state="readonly")
        unit_cb.grid(row=5, column=1, padx=6, pady=6)
        unit_cb.set(row.get("unit", self.UNIT_OPTIONS[0]))

        tk.Label(dlg, text="Value:").grid(row=6, column=0, sticky="e", padx=6, pady=6)
        value_entry = tk.Entry(dlg, width=20)
        value_entry.grid(row=6, column=1, padx=6, pady=6)
        value_entry.insert(0, str(row.get("value", "")))

        tk.Label(dlg, text="Document:").grid(row=7, column=0, sticky="e", padx=6, pady=6)
        doc_var = tk.StringVar(value=row.get("document", ""))
        doc_entry = tk.Entry(dlg, textvariable=doc_var, width=44, state="readonly")
        doc_entry.grid(row=7, column=1, padx=6, pady=6)
        tk.Button(dlg, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)).grid(row=7, column=2, padx=6, pady=6)

        def do_save():
            new_company = company_cb.get().strip().upper()
            new_month = month_cb.get().strip()
            new_year = year_entry.get().strip()
            new_type = type_entry.get().strip()
            new_sub = subtype_entry.get().strip()
            new_unit = unit_cb.get().strip()
            new_val = value_entry.get().strip()
            new_doc = doc_var.get().strip()

            if new_val != "" and not new_doc:
                messagebox.showerror("Validation", "Document is required when value is entered.")
                return
            try:
                if new_val != "":
                    Decimal(new_val)
            except Exception:
                messagebox.showerror("Validation", "Value must be numeric.")
                return

            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                update_sql = """
                UPDATE dbo.WaterWasteRecords
                SET company_unit = ?, month = ?, year = ?, type = ?, sub_type = ?, unit = ?, value = ?, document = ?, updated_at = GETDATE()
                WHERE id = ?;
                """
                cur.execute(update_sql, (new_company, new_month, new_year, new_type, new_sub, new_unit,
                                         float(new_val) if new_val != "" else None, new_doc, int(row["id"])))
                conn.commit()
                cur.close()
                conn.close()
                messagebox.showinfo("Saved", "Record updated.")
                dlg.destroy()
                self.refresh_view()
            except Exception as e:
                logging.exception("Error updating record")
                messagebox.showerror("Update Error", str(e))

        tk.Button(dlg, text="Save", bg=ACCENT, fg="white", command=do_save).grid(row=8, column=1, pady=10)
        tk.Button(dlg, text="Cancel", command=dlg.destroy).grid(row=8, column=2, pady=10)

    # --------- role & button state ----------
    def _apply_role_button_state(self):
        # Enable edit/delete only for manager/admin
        allowed = False
        role = getattr(self.controller, "user_role", "") or ""
        if role.strip().lower() in ("admin", "manager"):
            allowed = True
        if allowed:
            self.btn_edit.config(state="normal")
            self.btn_delete.config(state="normal")
        else:
            self.btn_edit.config(state="disabled")
            self.btn_delete.config(state="disabled")
            
    def tkraise(self, aboveThis=None):
        super().tkraise(aboveThis)
        try:
            # Re-evaluate role and enable/disable edit/delete accordingly
            self._apply_role_button_state()
            # Refresh data to reflect any changes and to re-check filters (optional)
            self.refresh_view()
        except Exception:
            # safe silent fail — don't crash UI if something unexpected happens here
            logging.exception("Error during WaterAndWasteWaterPage tkraise()")

    # --------- DB helpers & utilities ----------
    def _selected_row(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Please select a row first.")
            return None
        item = sel[0]
        values = self.tree.item(item, "values")
        cols = list(self.tree["columns"])
        return {cols[i]: values[i] for i in range(len(cols))}

    # (The edit/delete methods call _user_is_allowed_modify which now returns manager/admin only)

# ---------- DB helper functions (replace previous ones) ----------
def ensure_water_waste_table_exists():
    """
    Ensure the WaterWasteRecords table exists.
    """
    create_sql = """
    IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[WaterWasteRecords]') AND type in (N'U'))
    BEGIN
      CREATE TABLE [dbo].[WaterWasteRecords](
        id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255),
        entry_date DATETIME,
        month NVARCHAR(50),
        year NVARCHAR(10),
        company_unit NVARCHAR(255),
        category NVARCHAR(255),
        name NVARCHAR(255),
        type NVARCHAR(255),
        sub_type NVARCHAR(255),
        unit NVARCHAR(50),
        value NUMERIC(18,4),
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END
    """
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    cur.execute(create_sql)
    conn.commit()
    cur.close()
    conn.close()

def save_water_waste_rows(rows):
    """
    Save multiple rows (list of dicts).
    Rows expected to contain:
      email, entry_date (datetime), month (name), year, company_unit, category, name, type, sub_type, unit, value, document
    """
    ensure_water_waste_table_exists()
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    insert_sql = """
    INSERT INTO dbo.WaterWasteRecords
    (email, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, GETDATE(), GETDATE());
    """
    try:
        for r in rows:
            cur.execute(insert_sql, (
                r.get("email"),
                r.get("entry_date"),
                r.get("month"),
                r.get("year"),
                r.get("company_unit"),
                r.get("category"),
                r.get("name"),
                r.get("type"),
                r.get("sub_type"),
                r.get("unit"),
                r.get("value"),
                r.get("document")
            ))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


#-------------------------------
# ---------- WasteManagementPage (updated: adds tkraise role refresh) ----------
import os
import shutil
import logging
import csv
import subprocess
from decimal import Decimal
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# UI theme (match the wastewater page)
PRIMARY = "#ffffff"
ACCENT = "#2e7d32"
CARD_BG = "#ffffff"
PAGE_BG = "#f5f5f5"
FONT = ("Segoe UI", 10)
HEADER_FONT = ("Segoe UI", 12, "bold")

MONTH_NAMES = ["January","February","March","April","May","June","July","August","September","October","November","December"]

class WasteManagementPage(tk.Frame):
    """
    Waste Management page.
    - Company dropdown limited to FIXED_COMPANIES.
    - Validation: document required when value entered.
    - View tab with filters, export, edit/delete (role-based).
    """

    UNIT_OPTIONS = ["kg"]
    FIXED_COMPANIES = ["C-49","2B-4","C-91","B-37"]

    def __init__(self, parent, controller):
        super().__init__(parent, bg=PAGE_BG)
        self.controller = controller
       # self.upload_dir = os.path.join(os.getcwd(), "uploads", "waste_management")
       # os.makedirs(self.upload_dir, exist_ok=True)

        # Header
        header_bar = tk.Frame(self, bg=PRIMARY, height=48)
        header_bar.pack(fill="x", side="top")
        header_lbl = tk.Label(header_bar, text="Waste Management - RMX JOSS Carbon Emission Tracking",
                              bg=PRIMARY, fg="black", font=HEADER_FONT, pady=10)
        header_lbl.pack(side="left", padx=12)

        # Notebook
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=12, pady=12)

        # --------- Data Entry Tab ----------
        entry_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(entry_tab, text="Data Entry")

        card = tk.Frame(entry_tab, bg=CARD_BG, bd=1, relief="ridge")
        card.pack(fill="x", padx=13, pady=8)

        # Top controls: Company, Month, Year, Entry Date (entry date to right of year)
        tk.Label(card, text="Company / Unit:", bg=CARD_BG, font=FONT).grid(row=0, column=0, sticky="e", padx=8, pady=8)
        self.company_entry = ttk.Combobox(card, values=self.FIXED_COMPANIES, width=24, state="readonly")
        self.company_entry.grid(row=0, column=1, sticky="w", padx=8)
        cu = getattr(controller, "user_company_unit", "")
        if cu and cu.upper() in self.FIXED_COMPANIES:
            self.company_entry.set(cu.upper())
        else:
            self.company_entry.set(self.FIXED_COMPANIES[0])

        tk.Label(card, text="Month:", bg=CARD_BG, font=FONT).grid(row=0, column=2, sticky="e", padx=8)
        self.month_cb = ttk.Combobox(card, values=MONTH_NAMES, width=16, state="readonly")
        self.month_cb.grid(row=0, column=3, sticky="w", padx=8)
        self.month_cb.set(MONTH_NAMES[datetime.now().month - 1])

        tk.Label(card, text="Year:", bg=CARD_BG, font=FONT).grid(row=0, column=4, sticky="e", padx=8)
        years = [str(y) for y in range(datetime.now().year - 3, datetime.now().year + 3)]
        self.year_cb = ttk.Combobox(card, values=years, width=10, state="readonly")
        self.year_cb.grid(row=0, column=5, sticky="w", padx=8)
        self.year_cb.set(str(datetime.now().year))

        # Entry Date placed to the right of Year field
        self.entry_date_label = tk.Label(card, text=f"Entry Date: {datetime.now().strftime('%Y-%m-%d')}", bg=CARD_BG, font=FONT)
        self.entry_date_label.grid(row=0, column=6, sticky="w", padx=12)

        # Scrollable form area
        scroll_container = tk.Frame(entry_tab, bg=PAGE_BG)
        scroll_container.pack(fill="both", expand=True, padx=10, pady=(6,10))
        canvas = tk.Canvas(scroll_container, bg=PAGE_BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(scroll_container, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.form_inner = tk.Frame(canvas, bg=PAGE_BG)
        canvas.create_window((0,0), window=self.form_inner, anchor="nw")
        self.form_inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # Build form rows per provided list
        self.records = []
        r = 0
        sect_style = {"bg": PAGE_BG, "font": ("Segoe UI", 11, "bold")}

        # Hazardous waste
        tk.Label(self.form_inner, text="Hazardous waste", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(10,8)); r += 1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="ETP Sludge", sub_type="ETP Sludge", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="CFL", sub_type="CFL", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="Battery", sub_type="Battery", unit_default="litre"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="E-waste ", sub_type="E-waste", unit_default="nos"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="Needles", sub_type="Needles", unit_default="nos"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="Empty can", sub_type="Empty can", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Hazardous waste", type_="Used oil", sub_type="Used oil", unit_default="litre"); r+=1

        # Non-hazardous
        tk.Label(self.form_inner, text="Non-Hazardous waste - Textile ", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(10,8)); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Textile", sub_type="100% cotton", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Textile", sub_type="Other", unit_default="kg"); r+=1
        tk.Label(self.form_inner, text="Non-Hazardous waste", **sect_style).grid(row=r, column=0, columnspan=6, sticky="w", pady=(10,8)); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Plastic", sub_type="Plastic", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Cardboard", sub_type="Cardboard", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Food", sub_type="Food", unit_default="kg"); r+=1
        self._add_row(r, category="waste management", name="Non-Hazardous waste", type_="Metals", sub_type="Metals", unit_default="kg"); r+=1

        # Buttons row
        btn_frame = tk.Frame(self.form_inner, bg=PAGE_BG)
        btn_frame.grid(row=r, column=0, columnspan=6, pady=14)
        tk.Button(btn_frame, text="Submit", bg=ACCENT, fg="white", width=12, command=self.submit_all).pack(side="left", padx=8)
        tk.Button(btn_frame, text="Clear", width=12, command=self.clear_all).pack(side="left", padx=8)
        tk.Button(btn_frame, text="Home", width=12, command=lambda: controller.show_frame("HomePage")).pack(side="left", padx=8)

        # --------- View Tab ----------
        view_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(view_tab, text="View Data")

        filters = tk.Frame(view_tab, bg=PAGE_BG)
        filters.pack(fill="x", padx=10, pady=(10,4))
        tk.Label(filters, text="Company:", bg=PAGE_BG).grid(row=0, column=0, padx=6, sticky="e")
        self.view_company = ttk.Combobox(filters, values=self.FIXED_COMPANIES, width=20, state="readonly")
        self.view_company.grid(row=0, column=1, padx=6, sticky="w")
        self.view_company.set("")

        tk.Label(filters, text="Month:", bg=PAGE_BG).grid(row=0, column=2, padx=6, sticky="e")
        self.view_month = ttk.Combobox(filters, values=MONTH_NAMES + [""], width=18)
        self.view_month.grid(row=0, column=3, padx=6, sticky="w")
        self.view_month.set("")

        tk.Label(filters, text="Year:", bg=PAGE_BG).grid(row=0, column=4, padx=6, sticky="e")
        self.view_year = ttk.Combobox(filters, values=years + [""], width=10)
        self.view_year.grid(row=0, column=5, padx=6, sticky="w")
        self.view_year.set("")

        # Action buttons: Apply Filters, Export CSV, Edit, Delete (Edit/Delete to the right of Export)
        tk.Button(filters, text="Apply Filters", command=self.refresh_view).grid(row=0, column=6, padx=8)
        tk.Button(filters, text="Export CSV", command=self.export_csv).grid(row=0, column=7, padx=8)
        self.btn_edit = tk.Button(filters, text="Edit Selected", command=self.edit_selected)
        self.btn_edit.grid(row=0, column=8, padx=8)
        self.btn_delete = tk.Button(filters, text="Delete Selected", command=self.delete_selected)
        self.btn_delete.grid(row=0, column=9, padx=8)

        # Treeview
        table_frame = tk.Frame(view_tab)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(6,10))
        cols = ("id","entry_date","month","year","company_unit","category","name","type","sub_type","unit","value","document","email")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")
        for c in cols:
            self.tree.heading(c, text=c.replace("_"," ").title())
            if c in ("id","month","year","unit","value"):
                self.tree.column(c, width=80, anchor="center")
            elif c in ("entry_date","company_unit","type"):
                self.tree.column(c, width=140, anchor="center")
            elif c == "document":
                self.tree.column(c, width=200, anchor="w")
            else:
                self.tree.column(c, width=160, anchor="w")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True, side="left")
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        # Set button states by role
        self._apply_role_button_state()
        # initial load
        self.refresh_view()

    # ---------- helpers ----------
    def _add_row(self, row_index, category, name, type_, sub_type, unit_default="kg"):
        lbl = tk.Label(self.form_inner, text=f"{sub_type}:", bg=PAGE_BG, width=30, anchor="e")
        lbl.grid(row=row_index, column=0, padx=6, pady=6)
        # put this instead of the Combobox
        unit_var = tk.StringVar(value=(unit_default if unit_default in self.UNIT_OPTIONS else self.UNIT_OPTIONS[0]))
        unit_entry = tk.Entry(self.form_inner, textvariable=unit_var, width=8, state="readonly")
        unit_entry.grid(row=row_index, column=1, padx=6, pady=6, sticky="w")
       # later when storing, keep the widget reference but now it's an Entry
       # change the stored key to still be "unit_widget" so submit_all stays unchanged

        val_entry = tk.Entry(self.form_inner, width=14)
        val_entry.grid(row=row_index, column=2, padx=6, pady=6)
        doc_var = tk.StringVar()
        doc_entry = tk.Entry(self.form_inner, textvariable=doc_var, width=48, state="readonly")
        doc_entry.grid(row=row_index, column=3, columnspan=2, padx=6, pady=6, sticky="w")
        up_btn = tk.Button(self.form_inner, text="Upload", command=lambda dv=doc_var: self._upload_file(dv))
        up_btn.grid(row=row_index, column=5, padx=6, pady=6)

        self.records.append({
            "category": category,
            "name": name,
            "type": type_,
            "sub_type": sub_type,
            "unit_widget": unit_entry,
            "value_widget": val_entry,
            "document_var": doc_var
        })

    # Replace the page-local _upload_file method with this:
    def _upload_file(self, doc_var, unit_getter=None, name="Unknown", etype="Document"):
        """
        Open file dialog, save document using central DocumentManagementSystem, 
        and set doc_var to returned file path.
        unit_getter: callable returning unit string (e.g. self.company_entry.get)
        name: emission name / section label
        etype: emission type / sub-type
        """
        # let user pick file
        fp = filedialog.askopenfilename(
            filetypes=[
                ("All files","*.*"),
                ("PDF","*.pdf"),
                ("Excel","*.xlsx;*.xls"),
                ("Images","*.png;*.jpg;*.jpeg")
            ], title="Select document"
        )
        if not fp:
            return
    
        # compute unit (company/unit) and date string to pass to save_document
        unit_name = ""
        if callable(unit_getter):
            try:
                unit_name = unit_getter().strip()
            except Exception:
                unit_name = ""
        else:
            # fallback to currently selected company combobox if available
            unit_name = getattr(self, "company_entry", None)
            if hasattr(unit_name, "get"):
                unit_name = unit_name.get().strip()
            else:
                unit_name = ""
    
        # entry date / current date string
        upload_date_str = getattr(self, "current_date_label", None)
        if upload_date_str and hasattr(upload_date_str, "cget"):
            upload_date = upload_date_str.cget("text")
        else:
            upload_date = datetime.now().strftime("%Y-%m-%d")
    
        # determine uploader (controller.email)
        uploader = getattr(self.controller, "email", "")
    
        # role string passed into save_document is decided inside helper, but keep a role arg for compatibility
        role = "Admin" if getattr(self.controller, "user_role", "").lower() == "admin" else "User"
    
        # Call central DocumentManagementSystem.save_document
        try:
            meta = DocumentManagementSystem.save_document(fp, unit_name, upload_date, name, etype, uploader, role)
            doc_var.set(meta["file_path"])
            messagebox.showinfo("File Saved", f"Saved to:\n{meta['file_path']}")
        except Exception as e:
            logging.exception("File upload/save failed")
            messagebox.showerror("Upload Error", f"Failed to save document: {e}")


    def clear_all(self):
        for r in self.records:
            try:
                w = r["unit_widget"]
                # temporarily un-readonly to change value
                w.config(state="normal")
                w.delete(0, tk.END)
                w.insert(0, self.UNIT_OPTIONS[0])
                w.config(state="readonly")
            except Exception:
                pass
            r["value_widget"].delete(0, tk.END)
            r["document_var"].set("")

    # ---------- submit with validation ----------
    def submit_all(self):
        email = getattr(self.controller, "email", "")
        if not email:
            messagebox.showwarning("Validation", "Your login email is not available.")
            return

        company_unit = self.company_entry.get().strip()
        if not company_unit or company_unit.upper() not in self.FIXED_COMPANIES:
            messagebox.showwarning("Validation", f"Company must be one of: {', '.join(self.FIXED_COMPANIES)}")
            return
        company_unit = company_unit.upper()

        month = self.month_cb.get().strip()
        if month not in MONTH_NAMES:
            messagebox.showwarning("Validation", "Please select a valid month.")
            return
        year = self.year_cb.get().strip()
        entry_date = datetime.now()

        rows_to_insert = []
        for r in self.records:
            val_text = r["value_widget"].get().strip()
            doc = r["document_var"].get().strip()
            unit = r["unit_widget"].get().strip()

            # skip empty rows
            if val_text == "":
                continue

            # document required
            if not doc:
                messagebox.showerror("Validation Error", f"Document is required for {r['sub_type']}. Please upload.")
                return

            try:
                v = Decimal(val_text)
            except Exception:
                messagebox.showerror("Validation Error", f"Invalid numeric value for {r['sub_type']}: {val_text}")
                return

            rows_to_insert.append({
                "email": email,
                "entry_date": entry_date,
                "month": month,
                "year": year,
                "company_unit": company_unit,
                "category": r["category"],
                "name": r["name"],
                "type": r["type"],
                "sub_type": r["sub_type"],
                "unit": unit,
                "value": float(v),
                "document": doc
            })

        if not rows_to_insert:
            messagebox.showinfo("Nothing to Save", "No values were entered.")
            return

        try:
            save_waste_management_rows(rows_to_insert)
            messagebox.showinfo("Saved", f"Saved {len(rows_to_insert)} records.")
            self.clear_all()
            self.refresh_view()
        except Exception as e:
            logging.exception("Error saving rows")
            messagebox.showerror("Save Error", str(e))

    # ---------- View functions ----------
    def refresh_view(self):
        # update button state
        self._apply_role_button_state()

        comp = self.view_company.get().strip()
        month = self.view_month.get().strip()
        year = self.view_year.get().strip()

        sql = "SELECT id, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document, email FROM dbo.WaterWasteRecords WHERE 1=1"
        params = []
        if comp:
            sql += " AND company_unit = ?"
            params.append(comp)
        if month:
            sql += " AND month = ?"
            params.append(month)
        if year:
            sql += " AND year = ?"
            params.append(year)
        sql += " ORDER BY entry_date DESC, id DESC"

        try:
            conn = get_db_connection()
            if not conn:
                messagebox.showerror("DB Error", "DB connection not available.")
                return
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close()
            conn.close()
        except Exception as e:
            logging.exception("Error fetching view data")
            messagebox.showerror("DB Error", str(e))
            return

        # populate tree
        for i in self.tree.get_children():
            self.tree.delete(i)
        for r in rows:
            vals = list(r)
            try:
                vals[1] = vals[1].strftime("%Y-%m-%d %H:%M:%S") if vals[1] else ""
            except Exception:
                vals[1] = str(vals[1])
            self.tree.insert("", "end", values=vals)

    def export_csv(self):
        if not self.tree.get_children():
            messagebox.showinfo("Export", "No data to export. Apply filters first.")
            return
        fp = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files","*.csv")])
        if not fp:
            return
        cols = ("id","entry_date","month","year","company_unit","category","name","type","sub_type","unit","value","document","email")
        try:
            with open(fp, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(cols)
                for iid in self.tree.get_children():
                    row = self.tree.item(iid)["values"]
                    writer.writerow(row)
            messagebox.showinfo("Exported", f"Exported {len(self.tree.get_children())} rows to {fp}")
        except Exception as e:
            logging.exception("Export error")
            messagebox.showerror("Export Error", str(e))

    def _on_tree_double_click(self, event):
        item_id = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not item_id:
            return
        values = self.tree.item(item_id, "values")
        try:
            doc_index = list(self.tree["columns"]).index("document")
        except ValueError:
            doc_index = None
        if doc_index is None:
            return
        clicked_col_index = int(col.replace("#", "")) - 1
        if clicked_col_index == doc_index:
            doc_path = values[doc_index]
            if doc_path:
                self._open_file(doc_path)
            else:
                messagebox.showinfo("No Document", "No document stored for this row.")

    def _open_file(self, path):
        try:
            if os.name == "nt":
                os.startfile(path)
            else:
                if shutil.which("xdg-open"):
                    subprocess.Popen(["xdg-open", path])
                elif shutil.which("open"):
                    subprocess.Popen(["open", path])
                else:
                    messagebox.showinfo("Open File", f"Cannot automatically open files on this OS. File path:\n{path}")
        except Exception as e:
            logging.exception("Error opening file")
            messagebox.showerror("Open Error", str(e))

    # ---------- Edit/Delete ----------
    def _selected_row(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Please select a row first.")
            return None
        item = sel[0]
        values = self.tree.item(item, "values")
        cols = list(self.tree["columns"])
        return {cols[i]: values[i] for i in range(len(cols))}

    def _user_is_allowed_modify(self):
        # Only manager and admin can modify
        role = getattr(self.controller, "user_role", "") or ""
        return role.strip().lower() in ("admin", "manager")

    def edit_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to edit rows.")
            return
        row = self._selected_row()
        if not row:
            return
        self._open_edit_dialog(row)

    def delete_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to delete rows.")
            return
        row = self._selected_row()
        if not row:
            return
        if messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?"):
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                cur.execute("DELETE FROM dbo.WaterWasteRecords WHERE id = ?", (int(row["id"]),))
                conn.commit()
                cur.close()
                conn.close()
                messagebox.showinfo("Deleted", "Record deleted.")
                self.refresh_view()
            except Exception as e:
                logging.exception("Delete error")
                messagebox.showerror("Delete Error", str(e))

    def _open_edit_dialog(self, row):
        dlg = tk.Toplevel(self)
        dlg.title(f"Edit record #{row['id']}")
        dlg.transient(self)
        dlg.grab_set()

        tk.Label(dlg, text="Company / Unit:").grid(row=0, column=0, sticky="e", padx=6, pady=6)
        company_cb = ttk.Combobox(dlg, values=self.FIXED_COMPANIES, width=24, state="readonly")
        company_cb.grid(row=0, column=1, padx=6, pady=6)
        company_cb.set(row.get("company_unit", ""))

        tk.Label(dlg, text="Month:").grid(row=1, column=0, sticky="e", padx=6, pady=6)
        month_cb = ttk.Combobox(dlg, values=MONTH_NAMES, width=20, state="readonly")
        month_cb.grid(row=1, column=1, padx=6, pady=6)
        month_cb.set(row.get("month", ""))

        tk.Label(dlg, text="Year:").grid(row=2, column=0, sticky="e", padx=6, pady=6)
        year_entry = tk.Entry(dlg, width=12)
        year_entry.grid(row=2, column=1, padx=6, pady=6)
        year_entry.insert(0, row.get("year", ""))

        tk.Label(dlg, text="Type:").grid(row=3, column=0, sticky="e", padx=6, pady=6)
        type_entry = tk.Entry(dlg, width=20)
        type_entry.grid(row=3, column=1, padx=6, pady=6)
        type_entry.insert(0, row.get("type", ""))

        tk.Label(dlg, text="Sub Type:").grid(row=4, column=0, sticky="e", padx=6, pady=6)
        subtype_entry = tk.Entry(dlg, width=20)
        subtype_entry.grid(row=4, column=1, padx=6, pady=6)
        subtype_entry.insert(0, row.get("sub_type", ""))

        tk.Label(dlg, text="Unit:").grid(row=5, column=0, sticky="e", padx=6, pady=6)
        unit_cb = ttk.Combobox(dlg, values=self.UNIT_OPTIONS, width=12, state="readonly")
        unit_cb.grid(row=5, column=1, padx=6, pady=6)
        unit_cb.set(row.get("unit", self.UNIT_OPTIONS[0]))

        tk.Label(dlg, text="Value:").grid(row=6, column=0, sticky="e", padx=6, pady=6)
        value_entry = tk.Entry(dlg, width=20)
        value_entry.grid(row=6, column=1, padx=6, pady=6)
        value_entry.insert(0, str(row.get("value", "")))

        tk.Label(dlg, text="Document:").grid(row=7, column=0, sticky="e", padx=6, pady=6)
        doc_var = tk.StringVar(value=row.get("document", ""))
        doc_entry = tk.Entry(dlg, textvariable=doc_var, width=44, state="readonly")
        doc_entry.grid(row=7, column=1, padx=6, pady=6)
        tk.Button(dlg, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)).grid(row=7, column=2, padx=6, pady=6)

        def do_save():
            new_company = company_cb.get().strip().upper()
            new_month = month_cb.get().strip()
            new_year = year_entry.get().strip()
            new_type = type_entry.get().strip()
            new_sub = subtype_entry.get().strip()
            new_unit = unit_cb.get().strip()
            new_val = value_entry.get().strip()
            new_doc = doc_var.get().strip()

            if new_val != "" and not new_doc:
                messagebox.showerror("Validation", "Document is required when value is entered.")
                return
            try:
                if new_val != "":
                    Decimal(new_val)
            except Exception:
                messagebox.showerror("Validation", "Value must be numeric.")
                return

            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                update_sql = """
                UPDATE dbo.WaterWasteRecords
                SET company_unit = ?, month = ?, year = ?, type = ?, sub_type = ?, unit = ?, value = ?, document = ?, updated_at = GETDATE()
                WHERE id = ?;
                """
                cur.execute(update_sql, (new_company, new_month, new_year, new_type, new_sub, new_unit,
                                         float(new_val) if new_val != "" else None, new_doc, int(row["id"])))
                conn.commit()
                cur.close()
                conn.close()
                messagebox.showinfo("Saved", "Record updated.")
                dlg.destroy()
                self.refresh_view()
            except Exception as e:
                logging.exception("Error updating record")
                messagebox.showerror("Update Error", str(e))

        tk.Button(dlg, text="Save", bg=ACCENT, fg="white", command=do_save).grid(row=8, column=1, pady=10)
        tk.Button(dlg, text="Cancel", command=dlg.destroy).grid(row=8, column=2, pady=10)

    def _apply_role_button_state(self):
        role = getattr(self.controller, "user_role", "") or ""
        allowed = role.strip().lower() in ("admin", "manager")
        if allowed:
            self.btn_edit.config(state="normal")
            self.btn_delete.config(state="normal")
        else:
            self.btn_edit.config(state="disabled")
            self.btn_delete.config(state="disabled")

    # Ensure frame refreshes role and view when shown
    def tkraise(self, aboveThis=None):
        super().tkraise(aboveThis)
        try:
            # Re-evaluate role and enable/disable edit/delete accordingly
            self._apply_role_button_state()
            # Refresh data to reflect any changes and to re-check filters (optional)
            self.refresh_view()
        except Exception:
            # safe silent fail — don't crash UI if something unexpected happens here
            logging.exception("Error during WasteManagementPage tkraise()")

# ---------- DB helpers ----------
def ensure_water_waste_table_exists():
    """
    Ensure the WaterWasteRecords table exists.
    """
    create_sql = """
    IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[WaterWasteRecords]') AND type in (N'U'))
    BEGIN
      CREATE TABLE [dbo].[WaterWasteRecords](
        id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255),
        entry_date DATETIME,
        month NVARCHAR(50),
        year NVARCHAR(10),
        company_unit NVARCHAR(255),
        category NVARCHAR(255),
        name NVARCHAR(255),
        type NVARCHAR(255),
        sub_type NVARCHAR(255),
        unit NVARCHAR(50),
        value NUMERIC(18,4),
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END
    """
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    cur.execute(create_sql)
    conn.commit()
    cur.close()
    conn.close()

def save_waste_management_rows(rows):
    """
    Save rows to WaterWasteRecords table. rows is list of dicts with keys:
    email, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document
    """
    ensure_water_waste_table_exists()
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    insert_sql = """
    INSERT INTO dbo.WaterWasteRecords
    (email, entry_date, month, year, company_unit, category, name, type, sub_type, unit, value, document, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, GETDATE(), GETDATE());
    """
    try:
        for r in rows:
            cur.execute(insert_sql, (
                r.get("email"),
                r.get("entry_date"),
                r.get("month"),
                r.get("year"),
                r.get("company_unit"),
                r.get("category"),
                r.get("name"),
                r.get("type"),
                r.get("sub_type"),
                r.get("unit"),
                r.get("value"),
                r.get("document")
            ))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


# ---------------- analysisPage ----------------
class AnalysisPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self._charts_loaded = False
        self._current_data = None

        # Make page scrollable
        scroll = ScrollableFrame(self)
        scroll.pack(fill="both", expand=True)
        container = scroll.scrollable_frame
        
        tk.Label(container, text="RMX Joss Carbon Tracking System", font=(FONT_FAMILY,24,"bold"),
                 bg=BACKGROUND_COLOR, fg=TEXT_COLOR).pack(pady=10)

        # KPI Cards
        self.kpi_frame = tk.Frame(container, bg=BACKGROUND_COLOR)
        self.kpi_frame.pack(fill="x", padx=10, pady=5)
        self.kpi_total    = self._make_kpi("Total Emissions", "0.00 kg CO2e")
        self.kpi_scope1   = self._make_kpi("Scope 1 Emissions", "0.00 kg CO2e")
        self.kpi_scope2   = self._make_kpi("Scope 2 Emissions", "0.00 kg CO2e")
        self.kpi_top_unit = self._make_kpi("Top Emitting Company Unit", "N/A")
        self.kpi_top_type = self._make_kpi("Top Emitting Type", "N/A")
        self.kpi_top_cat  = self._make_kpi("Top Emission Category", "N/A")
        for c in (self.kpi_total, self.kpi_scope1, self.kpi_scope2,
                  self.kpi_top_unit, self.kpi_top_type, self.kpi_top_cat):
            c.pack(side="left", padx=10, pady=5)

        # Filters
        self.filter_frame = tk.Frame(container, bg=BACKGROUND_COLOR)
        self.filter_frame.pack(pady=10)
        self.filter_vars = {}
        self.filter_boxes = {}
        col = 0
        flts = [
            ("Company Unit:", "unit", ["All"]),
            ("Year:", "year", ["All"]),
            ("Financial Year:", "financial_year", ["All"]),
            ("Month:", "month", ["All"]),
            ("Category:", "emission_category", ["All"]),
            ("Name:", "emission_name", ["All"]),
            ("Type:", "emission_type", ["All"])
        ]
        for lbl, key, opts in flts:
            tk.Label(self.filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR).grid(row=0, column=col, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            # Use wider combobox for financial year
            width = 12 if key == "financial_year" else 10
            cb = ttk.Combobox(self.filter_frame, textvariable=var, values=opts, state="readonly", width=width)
            cb.grid(row=0, column=col+1, padx=3)
            cb.bind("<<ComboboxSelected>>", lambda e: self.update_analysis())
            self.filter_boxes[key] = cb
            col += 2

        # Y-Axis selector
        tk.Label(self.filter_frame, text="Y-Axis:", bg=BACKGROUND_COLOR, fg=TEXT_COLOR).grid(row=0, column=col, sticky="e")
        self.filter_vars["y_axis"] = tk.StringVar(value="Total")
        ycb = ttk.Combobox(self.filter_frame, textvariable=self.filter_vars["y_axis"],
                           values=["Total", "Value"], state="readonly", width=10)
        ycb.grid(row=0, column=col+1, padx=3)
        ycb.bind("<<ComboboxSelected>>", lambda e: self.update_analysis())

        # Apply and Reset buttons
        reset_btn = tk.Button(self.filter_frame, text="Reset Filters", command=self.reset_filters,
                              bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5)
        reset_btn.grid(row=0, column=col+3, padx=6)
        add_hover(reset_btn, DANGER_COLOR, DANGER_HOVER)

        # Vertical layout with scrollable sections
        sections_frame = tk.Frame(container, bg=BACKGROUND_COLOR)
        sections_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # 1) Charts section (stacked in a notebook but full width)
        charts_card = create_card(sections_frame, pady=5, padx=5, fill="both")
        charts_card.pack(fill="both", expand=True)
        self.chart_nb = ttk.Notebook(charts_card)
        self.chart_nb.pack(fill="both", expand=True)
        titles = ["Monthly by Type", "Distribution by Unit", "Yearly by Category", "Yearly by Type", "Yearly by Unit"]
        for idx, title in enumerate(titles, start=1):
            tab = tk.Frame(self.chart_nb, bg=BACKGROUND_COLOR)
            self.chart_nb.add(tab, text=title)
            cf = create_card(tab, pady=5, padx=5, fill="both")
            # Create figure (we manage layout via subplots_adjust during drawing)
            fig = Figure(figsize=(8,4.5), dpi=100)
            ax = fig.add_subplot(111)
            canvas = FigureCanvasTkAgg(fig, master=cf)
            canvas.get_tk_widget().pack(fill="both", expand=True)
            setattr(self, f"fig{idx}", fig)
            setattr(self, f"ax{idx}", ax)
            setattr(self, f"canvas{idx}", canvas)

       
        # 2) Insights section
        insights_card = create_card(sections_frame, pady=5, padx=5, fill="x")
        tk.Label(
            insights_card, 
            text="Insights", 
            bg=CARD_COLOR, fg=TEXT_COLOR, 
            font=(FONT_FAMILY, 12, "bold")
        ).pack(anchor="w", padx=10, pady=6)

        # Frame to hold 4 parts
        insights_frame = tk.Frame(insights_card, bg=CARD_COLOR)
        insights_frame.pack(fill="x", padx=10, pady=5)

        # Labels config
        parts = [
            ("General Insights", "summary_label"),
            ("Total Emission per Production", "total_emission_label"),
            ("Scope 1 per Production", "scope1_label"),
            ("Scope 2 per Production", "scope2_label"),
            ("Scope 3 per Production", "scope3_label"),
        ]

        for col, (title, attr) in enumerate(parts):
            frame = tk.Frame(insights_frame, bg=CARD_COLOR, bd=1, relief="groove")
            frame.grid(row=0, column=col, sticky="nsew", padx=5, pady=5)
            tk.Label(frame, text=title, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 10, "bold")).pack(anchor="w", pady=(2, 4))
            lbl = tk.Label(frame, text="", justify="left", bg=CARD_COLOR, fg=TEXT_COLOR, wraplength=200)
            lbl.pack(anchor="w", fill="x")
            setattr(self, attr, lbl)
        
        # Make grid columns expand equally
        for i in range(len(parts)):
            insights_frame.grid_columnconfigure(i, weight=1)


        # 3) Records table section
        table_card = create_card(sections_frame, pady=5, padx=5, fill="both")
        tk.Label(table_card, text="Records", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12,"bold")).pack(anchor="w", padx=10, pady=6)
        tf = tk.Frame(table_card, bg=CARD_COLOR)
        tf.pack(fill="both", expand=True, padx=10, pady=5)
        cols = ("Company Unit", "Emission Name", "Emission Type", "Total", "Document")
        self.table = ttk.Treeview(tf, columns=cols, show="headings", height=12)
        column_widths = [140, 160, 160, 120, 240]
        for i, c in enumerate(cols):
            self.table.heading(c, text=c)
            self.table.column(c, anchor="center", width=column_widths[i])
        vsb = ttk.Scrollbar(tf, orient="vertical", command=self.table.yview)
        self.table.configure(yscrollcommand=vsb.set)
        self.table.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.table.bind("<Double-1>", lambda e: self._open_document(e))

        # Navigation Buttons
        nav = tk.Frame(container, bg=BACKGROUND_COLOR)
        nav.pack(pady=10)
        for txt, cmd in [("Home", lambda: controller.show_frame("HomePage")),
                         ("Data Entry", lambda: controller.show_frame("DataEntryPage")),
                         ("Emissions", lambda: controller.show_frame("EmissionDataPage"))]:
            btn = tk.Button(nav, text=txt, command=cmd, bg=PRIMARY_COLOR, fg="white",
                            font=(FONT_FAMILY,12,"bold"), padx=15, pady=8)
            btn.pack(side="left", padx=5)
            add_hover(btn, PRIMARY_COLOR, PRIMARY_HOVER)

        # Load initial data asynchronously
        self._load_initial_data()

    def _load_initial_data(self):
        """Load initial data asynchronously to avoid blocking UI."""
        def load_data():
            try:
                # Use cached data if available, otherwise load
                if not emission_records or (time.time() - _last_load_time) > _cache_duration:
                    load_emission_records()
                # Schedule UI update on main thread
                self.after(0, self.update_analysis)
            except Exception as e:
                logging.error(f"Error loading initial data: {str(e)}")
        
        thread = threading.Thread(target=load_data, daemon=True)
        thread.start()

    def _make_kpi(self, title, val):
        frm = tk.Frame(self.kpi_frame, bg="white", bd=2, relief="solid", padx=10, pady=5)
        tk.Label(frm, text=title, font=(FONT_FAMILY,10,"bold"), bg="white", fg=TEXT_COLOR).pack()
        lbl = tk.Label(frm, text=val, font=(FONT_FAMILY,12), bg="white", fg=TEXT_COLOR)
        lbl.pack()
        frm.lbl = lbl
        return frm

    def _open_document(self, event):
        item = self.table.identify_row(event.y)
        if not item:
            return
        doc = self.table.item(item, "values")[4]  # Document is now at index 4
        if doc and os.path.exists(doc):
            try:
                os.startfile(doc)
            except Exception as e:
                messagebox.showerror("Error", f"Cannot open:\n{e}")
        else:
            messagebox.showerror("No File", "Document not found.")

    def reset_filters(self):
        for key, var in self.filter_vars.items():
            if key == "y_axis":
                var.set("Total")
            else:
                var.set("All")
        self.update_analysis()

    def update_analysis(self):
        # Use cached data if available, otherwise load
        if not emission_records or (time.time() - _last_load_time) > _cache_duration:
            load_emission_records()
            
        # Update filter options with current data
        self._update_filter_options()
            
        # Check if data has changed
        current_data_hash = hash(str(emission_records))
        # Always recompute using current filters to ensure Apply Filters works
        self._current_data = current_data_hash
            
        df = pd.DataFrame(emission_records, columns=[
            "Email", "Entry Date", "Month", "Year", "Company Unit", "Emission Category",
            "Emission Name", "Emission Type", "Sub_Emission_Name", "Factor", "Value", "Total", "Remarks", "Document"
        ])
        df["Year"]  = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
        df["Total"] = pd.to_numeric(df["Total"], errors="coerce").fillna(0)
        df["Value"] = pd.to_numeric(df["Value"], errors="coerce").fillna(0)
        mo_order = ["January", "February", "March", "April", "May", "June",
                    "July", "August", "September", "October", "November", "December"]

        # filter
        fv, df_f = self.filter_vars, df.copy()
        if fv["unit"].get() != "All":
            df_f = df_f[df_f["Company Unit"] == fv["unit"].get()]
        if fv["year"].get() != "All":
            df_f = df_f[df_f["Year"] == int(fv["year"].get())]
        if fv["financial_year"].get() != "All":
            # Parse financial year (e.g., "2023-2024")
            fy_start, fy_end = fv["financial_year"].get().split("-")
            fy_start, fy_end = int(fy_start), int(fy_end)
            
            # Create mask for financial year filtering (April of start year to March of end year)
            def is_in_financial_year(row):
                year = row["Year"]
                month = row["Month"]
                month_num = mo_order.index(month) + 1  # 1-12
                
                # April (4) to December (12) of start year
                if year == fy_start and month_num >= 4:
                    return True
                # January (1) to March (3) of end year
                elif year == fy_end and month_num <= 3:
                    return True
                return False
            
            df_f = df_f[df_f.apply(is_in_financial_year, axis=1)]
        if fv["month"].get() != "All":
            df_f = df_f[df_f["Month"] == fv["month"].get()]
        if fv["emission_category"].get() != "All":
            df_f = df_f[df_f["Emission Category"] == fv["emission_category"].get()]
        if fv["emission_name"].get() != "All":
            df_f = df_f[df_f["Emission Name"] == fv["emission_name"].get()]
        if fv["emission_type"].get() != "All":
            df_f = df_f[df_f["Emission Type"] == fv["emission_type"].get()]

        y_field = fv["y_axis"].get()

        # determine unit suffix
        emission_name_units = {"Fuel": "L", "Refrigerants": "kg", "Electricity": "kWh"}
        if y_field == "Total":
            unit_suffix = "kg CO2e"
        else:
            en = fv["emission_name"].get()
            unit_suffix = emission_name_units.get(en, "") if en != "All" else ""

        # Update KPIs and summary first (fast)
        self._update_kpis_and_summary(df_f, y_field, unit_suffix)
        
        # Update charts asynchronously (slow)
        self._update_charts_async(df_f, y_field, unit_suffix, mo_order)

    def _update_filter_options(self):
        """Update filter dropdown options based on available data."""
        if not emission_records:
            return
        # Get unique values for each filter from the data
        company_units = sorted(set(record[4] for record in emission_records if record[4]))
        years = sorted(set(int(record[3]) for record in emission_records if record[3] and str(record[3]).isdigit()))
        months = sorted(set(record[2] for record in emission_records if record[2]))
        categories = sorted(set(record[5] for record in emission_records if record[5]))
        names = sorted(set(record[6] for record in emission_records if record[6]))
        types = sorted(set(record[7] for record in emission_records if record[7]))
        # Generate financial years from available years
        financial_years = []
        if years:
            min_year = min(years)
            max_year = max(years)
            for year in range(min_year, max_year + 1):
                financial_years.append(f"{year}-{year+1}")
        # Update combobox values
        self.filter_boxes["unit"]["values"] = ["All"] + company_units
        self.filter_boxes["year"]["values"] = ["All"] + [str(y) for y in years]
        self.filter_boxes["financial_year"]["values"] = ["All"] + financial_years
        self.filter_boxes["month"]["values"] = ["All"] + months
        self.filter_boxes["emission_category"]["values"] = ["All"] + categories
        self.filter_boxes["emission_name"]["values"] = ["All"] + names
        self.filter_boxes["emission_type"]["values"] = ["All"] + types

    def _update_kpis_and_summary(self, df_f=None, y_field="Total", unit_suffix="kg CO2e"):
        """Update KPIs and summary quickly without charts."""
        if df_f is None:
            # Use cached data
            if not emission_records:
                return
            df = pd.DataFrame(emission_records, columns=[
                "Email", "Entry Date", "Month", "Year", "Company Unit", "Emission Category",
                "Emission Name", "Emission Type", "Sub_Emission_Name", "Factor", "Value", "Total", "Remarks", "Document"
            ])
            df["Year"] = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
            df["Total"] = pd.to_numeric(df["Total"], errors="coerce").fillna(0)
            df["Value"] = pd.to_numeric(df["Value"], errors="coerce").fillna(0)
            df_f = df.copy()
        # KPIs
        total = df_f[y_field].sum()
        s1    = df_f[df_f["Emission Category"]=="Scope1"][y_field].sum()
        s2    = df_f[df_f["Emission Category"]=="Scope2"][y_field].sum()
        unit_sum = df_f.groupby("Company Unit")[y_field].sum()
        top_unit= unit_sum.idxmax() if not unit_sum.empty else "N/A"
        type_sum= df_f.groupby("Emission Type")[y_field].sum()
        top_type= type_sum.idxmax() if not type_sum.empty else "N/A"
        cat_sum = df_f.groupby("Emission Category")[y_field].sum()
        top_cat = cat_sum.idxmax() if not cat_sum.empty else "N/A"

        self.kpi_total.lbl.config(text=f"{total:.2f} {unit_suffix}")
        self.kpi_scope1.lbl.config(text=f"{s1:.2f} {unit_suffix}")
        self.kpi_scope2.lbl.config(text=f"{s2:.2f} {unit_suffix}")
        self.kpi_top_unit.lbl.config(text=top_unit)
        self.kpi_top_type.lbl.config(text=top_type)
        self.kpi_top_cat.lbl.config(text=top_cat)

        # Summary
        if not df_f.empty and total>0:
            monthly_sum = df_f.groupby("Month")[y_field].sum()
            mo_order = ["January", "February", "March", "April", "May", "June",
                        "July", "August", "September", "October", "November", "December"]
            monthly_sum = monthly_sum.reindex(mo_order, fill_value=0)
            high_m, high_v = monthly_sum.idxmax(), monthly_sum.max()
            low_m, low_v   = monthly_sum.idxmin(), monthly_sum.min()
            low_unit = unit_sum.idxmin() if not unit_sum.empty else "N/A"
            low_u_val= unit_sum.min() if not unit_sum.empty else 0
            scope1 = cat_sum.get("Scope1",0)
            scope2 = cat_sum.get("Scope2",0)
            scope3 = cat_sum.get("Scope3",0)
            tot_scope = scope1 + scope2 + scope3
            if tot_scope == 0:
                tot_scope = 1.0
            p1 = scope1 / tot_scope * 100
            p2 = scope2 / tot_scope * 100
            p3 = scope3 / tot_scope * 100
            emp_cnt = df_f.groupby("Email").size()
            top_emp = emp_cnt.idxmax() if not emp_cnt.empty else "N/A"
            top_emp_ct = emp_cnt.max() if not emp_cnt.empty else 0
            val_sum = df_f.groupby("Emission Type")["Value"].sum()
         
            lines = [
                f"Monthly Trends: ↑ {high_m} ({high_v:.2f} {unit_suffix}), ↓ {low_m} ({low_v:.2f} {unit_suffix}).",
                f"Company Units: ↑ {top_unit} ({unit_sum.max():.2f} {unit_suffix}), ↓ {low_unit} ({low_u_val:.2f} {unit_suffix}).",
                f"Scopes: Scope1 {scope1:.2f} {unit_suffix} ({p1:.1f}%), Scope2 {scope2:.2f} {unit_suffix} ({p2:.1f}%), Scope3 {scope3:.2f} {unit_suffix} ({p3:.1f}%).",
                f"Top User: {top_emp} ({top_emp_ct} entries).",
                f"Top Emission Type: {top_type} ({type_sum.max():.2f} {unit_suffix})."
                 ]
            summary_text = "\n\n".join("• "+ln for ln in lines)
        else:
            summary_text = "No data to analyze."
        self.summary_label.config(text=summary_text)  
                        
        

    # robust per-production computation and clearer logging
        import logging

        prod_units = 0.0
        prod_rows_count = 0

        # 1. Find ProductionDataPage instance
        prod_page = None
        frames = getattr(self.controller, "frames", None)
        if isinstance(frames, dict):
            prod_page = frames.get("ProductionDataPage") or next(
                (v for k, v in frames.items() if k.lower().startswith("production") or hasattr(v, "production_data")), None
            )
        else:
            # fallback to controller helper if present
            try:
                prod_page = self.controller.get_frame("ProductionDataPage")
            except Exception:
                prod_page = None

        if prod_page is None:
            logging.warning("ProductionDataPage not found on controller. Cannot compute per-production KPIs.")
        else:
            # prefer filtered_data (user-filtered) then production_data
            prod_list = getattr(prod_page, "filtered_data", None) or getattr(prod_page, "production_data", None) or []
            # if empty try to load synchronously (safe fallback)
            if not prod_list and hasattr(prod_page, "_load_production_data"):
                try:
                    prod_page._load_production_data()
                    prod_list = getattr(prod_page, "filtered_data", None) or getattr(prod_page, "production_data", None) or []
                except Exception as e:
                    logging.exception("Failed to load production data: %s", e)

            # gather current analysis filters to match emissions filtering
            fv = getattr(self, "filter_vars", {}) or {}
            f_unit = fv.get("unit").get() if "unit" in fv and fv.get("unit") else "All"
            f_year = fv.get("year").get() if "year" in fv and fv.get("year") else "All"
            f_month = fv.get("month").get() if "month" in fv and fv.get("month") else "All"
            f_fy = fv.get("financial_year").get() if "financial_year" in fv and fv.get("financial_year") else "All"

            mo_order = ["January","February","March","April","May","June","July","August","September","October","November","December"]

            for rec in prod_list:
                # rec layout: [Data Source, Item, company_unit, qty, Month, Year, UOM]
                try:
                    qty_raw = rec[3]
                    if qty_raw is None:
                        qty = 0.0
                    elif isinstance(qty_raw, Decimal):
                        qty = float(qty_raw)
                    else:
                        # remove commas, trim
                        qty = float(str(qty_raw).replace(",", "").strip())
                except Exception:
                    qty = 0.0

                # apply same filters as emissions analysis
                if f_unit != "All" and rec[2] != f_unit:
                    continue
                if f_year != "All" and str(rec[5]) != str(f_year):
                    continue
                if f_month != "All" and rec[4] != f_month:
                    continue
                if f_fy != "All":
                    try:
                        fy_start, fy_end = f_fy.split("-")
                        fy_start, fy_end = int(fy_start), int(fy_end)
                        year = int(rec[5]) if rec[5] is not None else 0
                        month_num = mo_order.index(rec[4]) + 1 if rec[4] in mo_order else 0
                        if not ((year == fy_start and month_num >= 4) or (year == fy_end and month_num <= 3)):
                            continue
                    except Exception:
                        # if parsing fails, skip fy filter
                        pass

                prod_units += qty
                prod_rows_count += 1

        # diagnostic logging
        logging.info("Production rows considered: %d, total production qty: %s", prod_rows_count, prod_units)

        # compute and set labels
        if prod_units and prod_units > 0:
            per_total = total / prod_units
            per_s1 = s1 / prod_units
            per_s2 = s2 / prod_units
            per_s3 = (cat_sum.get("Scope3", 0)) / prod_units
            unit_label = unit_suffix or ""
            self.total_emission_label.config(text=f"{per_total:.2f} {unit_label}/piece")
            self.scope1_label.config(text=f"{per_s1:.2f} {unit_label}/piece")
            self.scope2_label.config(text=f"{per_s2:.2f} {unit_label}/piece")
            self.scope3_label.config(text=f"{per_s3:.2f} {unit_label}/piece")
        else:
            # include brief debug hint so you can see why it's N/A
            if prod_page is None:
                self.total_emission_label.config(text="N/A (no Production page)")
            elif prod_rows_count == 0:
                self.total_emission_label.config(text="N/A (no matching production rows)")
            else:
                self.total_emission_label.config(text="N/A")
            self.scope1_label.config(text="N/A")
            self.scope2_label.config(text="N/A")
            self.scope3_label.config(text="N/A")


  
    def _update_charts_async(self, df_f, y_field, unit_suffix, mo_order):
        """Update charts asynchronously to avoid blocking UI."""
        def update_charts():
            try:
                self._update_charts(df_f, y_field, unit_suffix, mo_order)
                self._charts_loaded = True
            except Exception as e:
                logging.error(f"Error updating charts: {str(e)}")
        
        thread = threading.Thread(target=update_charts, daemon=True)
        thread.start()

    def _update_charts(self, df_f, y_field, unit_suffix, mo_order):
        """Update all charts with the filtered data."""
        # Chart 1: Monthly by Type
        pivot1 = df_f.pivot_table(index="Month", columns="Emission Name", values=y_field,
                                  aggfunc="sum", fill_value=0)
        ax1 = self.ax1; ax1.clear()
        months1 = [m for m in mo_order if m in pivot1.index]
        idxs1 = np.arange(len(months1))
        cols1 = pivot1.columns.tolist()
        bw1 = 0.8/len(cols1) if cols1 else 0.8
        for i,col in enumerate(cols1):
            ax1.bar(idxs1 + i*bw1, pivot1.loc[months1, col], bw1, label=col)
        ax1.set_xticks(idxs1 + bw1*(len(cols1)-1)/2 if cols1 else idxs1)
        ax1.set_xticklabels(months1, rotation=45)
        ax1.set_title("Monthly Emissions by Type")
        ax1.set_ylabel(f"{y_field} ({unit_suffix})" if unit_suffix else y_field)
        ax1.grid(axis="y", linestyle="--")
        h1,l1 = ax1.get_legend_handles_labels()
        if h1: ax1.legend(bbox_to_anchor=(1.02,1), loc="upper left")
        ax1.ticklabel_format(style="plain", axis="y")
        try:
            self.fig1.subplots_adjust(bottom=0.28, right=0.82)
        except Exception:
            pass
        self.canvas1.draw()

        # Chart 2: Distribution by Unit
        pivot2 = df_f.groupby("Company Unit")[y_field].sum()
        ax2 = self.ax2; ax2.clear()
        if not pivot2.empty:
            ax2.pie(pivot2.values, labels=pivot2.index, autopct='%1.1f%%', startangle=90)
            ax2.set_title("Emissions Distribution by Unit")
        else:
            ax2.text(0.5, 0.5, "No Data", ha="center", va="center", transform=ax2.transAxes)
        try:
            self.fig2.subplots_adjust(bottom=0.15, right=0.92)
        except Exception:
            pass
        self.canvas2.draw()

        # Chart 3: Yearly by Category
        pivot3 = df_f.pivot_table(index="Year", columns="Emission Category", values=y_field,
                                  aggfunc="sum", fill_value=0)
        ax3 = self.ax3; ax3.clear()
        yrs3 = sorted(pivot3.index)
        idxs3 = np.arange(len(yrs3))
        cols3 = pivot3.columns.tolist()
        bw3 = 0.8/len(cols3) if cols3 else 0.8
        for i,col in enumerate(cols3):
            ax3.bar(idxs3 + i*bw3, pivot3[col], bw3, label=col)
        ax3.set_xticks(idxs3 + bw3*(len(cols3)-1)/2 if cols3 else idxs3)
        ax3.set_xticklabels(yrs3, rotation=45)
        ax3.set_title("Yearly Emissions by Category")
        ax3.set_ylabel(f"{y_field} ({unit_suffix})" if unit_suffix else y_field)
        ax3.grid(axis="y", linestyle="--")
        h3,l3 = ax3.get_legend_handles_labels()
        if h3: ax3.legend(bbox_to_anchor=(1.02,1), loc="upper left")
        ax3.ticklabel_format(style="plain", axis="y")
        try:
            self.fig3.subplots_adjust(bottom=0.25, right=0.82)
        except Exception:
            pass
        self.canvas3.draw()

        # Chart 4: Yearly by name
        pivot4 = df_f.pivot_table(index="Year", columns="Emission Name", values=y_field,
                                  aggfunc="sum", fill_value=0)
        ax4 = self.ax4; ax4.clear()
        yrs4 = sorted(pivot4.index)
        idxs4 = np.arange(len(yrs4))
        cols4 = pivot4.columns.tolist()
        bw4 = 0.8/len(cols4) if cols4 else 0.8
        for i,col in enumerate(cols4):
            ax4.bar(idxs4 + i*bw4, pivot4[col], bw4, label=col)
        ax4.set_xticks(idxs4 + bw4*(len(cols4)-1)/2 if cols4 else idxs4)
        ax4.set_xticklabels(yrs4, rotation=45)
        ax4.set_title("Yearly Emissions by Name")
        ax4.set_ylabel(f"{y_field} ({unit_suffix})" if unit_suffix else y_field)
        ax4.grid(axis="y", linestyle="--")
        h4,l4 = ax4.get_legend_handles_labels()
        if h4: ax4.legend(bbox_to_anchor=(1.02,1), loc="upper left")
        ax4.ticklabel_format(style="plain", axis="y")
        try:
            self.fig4.subplots_adjust(bottom=0.25, right=0.82)
        except Exception:
            pass
        self.canvas4.draw()

        # Chart 5: Yearly by Unit
        pivot5 = df_f.pivot_table(index="Year", columns="Company Unit", values=y_field,
                                  aggfunc="sum", fill_value=0)
        ax5 = self.ax5; ax5.clear()
        yrs5 = sorted(pivot5.index)
        idxs5 = np.arange(len(yrs5))
        cols5 = pivot5.columns.tolist()
        bw5 = 0.8/len(cols5) if cols5 else 0.8
        for i,col in enumerate(cols5):
            ax5.bar(idxs5 + i*bw5, pivot5[col], bw5, label=col)
        ax5.set_xticks(idxs5 + bw5*(len(cols5)-1)/2 if cols5 else idxs5)
        ax5.set_xticklabels(yrs5, rotation=45)
        ax5.set_title("Yearly Emissions by Unit")
        ax5.set_ylabel(f"{y_field} ({unit_suffix})" if unit_suffix else y_field)
        ax5.grid(axis="y", linestyle="--")
        h5,l5 = ax5.get_legend_handles_labels()
        if h5: ax5.legend(bbox_to_anchor=(1.02,1), loc="upper left")
        ax5.ticklabel_format(style="plain", axis="y")
        try:
            self.fig5.subplots_adjust(bottom=0.25, right=0.82)
        except Exception:
            pass
        self.canvas5.draw()

        # Update table
        for item in self.table.get_children():
            self.table.delete(item)
        #top_records = df_f.nlargest(20, y_field)
        for _, row in df_f.iterrows():
            self.table.insert("", "end", values=(row["Company Unit"], row["Emission Name"], row["Emission Type"], 
                                                f"{row[y_field]:.2f}", row["Document"]))

    def tkraise(self, above=None):
        self.update_analysis()
        super().tkraise(above)
#-----------------------------------------------------

## --------- BusinessTravelPage (fixed: uses section frames and pack; no huge grid rows) ----------
import os
import shutil
import subprocess
import logging
import csv
from decimal import Decimal
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

PRIMARY = "#7B0A12"
ACCENT = "#2e7d32"
CARD_BG = "#ffffff"
PAGE_BG = "#f5f5f5"
FONT = ("Segoe UI", 10)
HEADER_FONT = ("Segoe UI", 12, "bold")

MONTH_NAMES = ["January","February","March","April","May","June","July","August","September","October","November","December"]
FIXED_COMPANIES = ["C-49","2B-4","C-91","B-37"]
YEARS = [str(y) for y in range(datetime.now().year - 3, datetime.now().year + 3)]

class BusinessTravelPage(tk.Frame):
    """
    Business Travel page (fixed).
    - Uses per-section frames and pack for dynamic rows (no large grid indexes).
    - Saves all section rows into BusinessTravelRecords table (created if not exists).
    - Role-based edit/delete (admin/manager).
    """

    def __init__(self, parent, controller):
        super().__init__(parent, bg=PAGE_BG)
        self.controller = controller
        #self.upload_dir = os.path.join(os.getcwd(), "uploads", "business_travel")
        #os.makedirs(self.upload_dir, exist_ok=True)

        # Header
        header_bar = tk.Frame(self, bg=PRIMARY, height=48)
        header_bar.pack(fill="x", side="top")
        header_lbl = tk.Label(header_bar, text="Business Travel - RMX JOSS Carbon Emission Tracking",
                              bg=PRIMARY, fg="white", font=HEADER_FONT, pady=10)
        header_lbl.pack(side="left", padx=12)

        # Notebook
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=12, pady=12)

        # Data Entry tab
        entry_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(entry_tab, text="Data Entry")

        top_card = tk.Frame(entry_tab, bg=CARD_BG, bd=1, relief="ridge")
        top_card.pack(fill="x", padx=10, pady=6)

        # Top controls
        tk.Label(top_card, text="Company / Unit:", bg=CARD_BG, font=FONT).grid(row=0, column=0, sticky="e", padx=8, pady=8)
        self.company_cb = ttk.Combobox(top_card, values=FIXED_COMPANIES, width=22, state="readonly")
        self.company_cb.grid(row=0, column=1, sticky="w", padx=8)
        cu = getattr(controller, "user_company_unit", "")
        if cu and cu.upper() in FIXED_COMPANIES:
            self.company_cb.set(cu.upper())
        else:
            self.company_cb.set(FIXED_COMPANIES[0])

        tk.Label(top_card, text="Month:", bg=CARD_BG, font=FONT).grid(row=0, column=2, sticky="e", padx=8)
        self.month_cb = ttk.Combobox(top_card, values=MONTH_NAMES, width=16, state="readonly")
        self.month_cb.grid(row=0, column=3, sticky="w", padx=8)
        self.month_cb.set(MONTH_NAMES[datetime.now().month - 1])

        tk.Label(top_card, text="Year:", bg=CARD_BG, font=FONT).grid(row=0, column=4, sticky="e", padx=8)
        self.year_cb = ttk.Combobox(top_card, values=YEARS, width=10, state="readonly")
        self.year_cb.grid(row=0, column=5, sticky="w", padx=8)
        self.year_cb.set(str(datetime.now().year))

        self.entry_date_lbl = tk.Label(top_card, text=f"Entry Date: {datetime.now().strftime('%Y-%m-%d')}", bg=CARD_BG, font=FONT)
        self.entry_date_lbl.grid(row=0, column=6, sticky="w", padx=12)

        # Scrollable container for the sections
        container = tk.Frame(entry_tab, bg=PAGE_BG)
        container.pack(fill="both", expand=True, padx=10, pady=(6,10))
        canvas = tk.Canvas(container, bg=PAGE_BG, highlightthickness=0)
        vscroll = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)
        vscroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(canvas, bg=PAGE_BG)
        canvas.create_window((0,0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # --- Flights section ---
        flights_header = tk.Frame(self.inner, bg=PAGE_BG)
        flights_header.pack(fill="x", pady=(6,4))
        tk.Label(flights_header, text="Flights", bg=PAGE_BG, font=("Segoe UI",11,"bold")).pack(side="left")
        tk.Button(flights_header, text="Add Flight", command=self._add_flight_row).pack(side="right")

        self.flights_frame = tk.Frame(self.inner, bg=PAGE_BG)
        self.flights_frame.pack(fill="x", padx=6, pady=(0,8))

        # create one default flight row
        self.flight_rows = []
        self._add_flight_row()

        # --- Hotels section ---
        hotels_header = tk.Frame(self.inner, bg=PAGE_BG)
        hotels_header.pack(fill="x", pady=(6,4))
        tk.Label(hotels_header, text="Hotels", bg=PAGE_BG, font=("Segoe UI",11,"bold")).pack(side="left")
        tk.Button(hotels_header, text="Add Hotel", command=self._add_hotel_row).pack(side="right")

        self.hotels_frame = tk.Frame(self.inner, bg=PAGE_BG)
        self.hotels_frame.pack(fill="x", padx=6, pady=(0,8))

        self.hotel_rows = []
        self._add_hotel_row()

        # --- Vehicles section ---
        vehicles_header = tk.Frame(self.inner, bg=PAGE_BG)
        vehicles_header.pack(fill="x", pady=(6,4))
        tk.Label(vehicles_header, text="Business Travel (Vehicles)", bg=PAGE_BG, font=("Segoe UI",11,"bold")).pack(side="left")
        tk.Button(vehicles_header, text="Add Vehicle", command=self._add_vehicle_row).pack(side="right")

        self.vehicles_frame = tk.Frame(self.inner, bg=PAGE_BG)
        self.vehicles_frame.pack(fill="x", padx=6, pady=(0,8))

        self.vehicle_rows = []
        self._add_vehicle_row()

        # Buttons
        btns = tk.Frame(self.inner, bg=PAGE_BG)
        btns.pack(fill="x", pady=12)
        tk.Button(btns, text="Submit All", bg=ACCENT, fg="white", width=14, command=self.submit_all).pack(side="left", padx=8)
        tk.Button(btns, text="Clear All", width=14, command=self.clear_all).pack(side="left", padx=8)
        tk.Button(btns, text="Home", width=12, command=lambda: controller.show_frame("HomePage")).pack(side="left", padx=8)

        # ---------------- View Tab ----------------
        view_tab = tk.Frame(notebook, bg=PAGE_BG)
        notebook.add(view_tab, text="View Data")

        filters = tk.Frame(view_tab, bg=PAGE_BG)
        filters.pack(fill="x", padx=10, pady=(10,4))
        tk.Label(filters, text="Company:", bg=PAGE_BG).grid(row=0, column=0, padx=6, sticky="e")
        self.view_company = ttk.Combobox(filters, values=FIXED_COMPANIES, width=20, state="readonly")
        self.view_company.grid(row=0, column=1, padx=6, sticky="w")
        self.view_company.set("")

        tk.Label(filters, text="Month:", bg=PAGE_BG).grid(row=0, column=2, padx=6, sticky="e")
        self.view_month = ttk.Combobox(filters, values=MONTH_NAMES + [""], width=18)
        self.view_month.grid(row=0, column=3, padx=6, sticky="w")
        self.view_month.set("")

        tk.Label(filters, text="Year:", bg=PAGE_BG).grid(row=0, column=4, padx=6, sticky="e")
        self.view_year = ttk.Combobox(filters, values=YEARS + [""], width=10)
        self.view_year.grid(row=0, column=5, padx=6, sticky="w")
        self.view_year.set("")

        tk.Button(filters, text="Apply Filters", command=self.refresh_view).grid(row=0, column=6, padx=8)
        tk.Button(filters, text="Export CSV", command=self.export_csv).grid(row=0, column=7, padx=8)
        self.btn_edit = tk.Button(filters, text="Edit Selected", command=self.edit_selected)
        self.btn_edit.grid(row=0, column=8, padx=8)
        self.btn_delete = tk.Button(filters, text="Delete Selected", command=self.delete_selected)
        self.btn_delete.grid(row=0, column=9, padx=8)

        # Treeview columns
        table_frame = tk.Frame(view_tab)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(6,10))
        cols = (
            "id","entry_date","month","year","company_unit","category","section",
            "origin","destination","travel_class","trip_type","flight_co2e",
            "country","rooms","nights","hotel_factor","hotel_co2e",
            "vehicle","vehicle_type","fuel","unit","vehicle_factor","distance","vehicle_co2e",
            "document","email"
        )
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")
        for c in cols:
            self.tree.heading(c, text=c.replace("_"," ").title())
            if c in ("id","month","year","unit"):
                self.tree.column(c, width=80, anchor="center")
            elif c in ("entry_date","company_unit","section","document"):
                self.tree.column(c, width=140, anchor="center")
            else:
                self.tree.column(c, width=120, anchor="w")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True, side="left")
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        # initial role button state and load
        self._apply_role_button_state()
        self.refresh_view()

    # ----------------- section row helpers using pack -----------------
    def _add_flight_row(self):
        frame = tk.Frame(self.flights_frame, bg=PAGE_BG, bd=1, relief="groove", padx=6, pady=6)
        frame.pack(fill="x", pady=4)

        origin = tk.Entry(frame, width=10); tk.Label(frame, text="Origin:").grid(row=0,column=0,sticky="e"); origin.grid(row=0,column=1,sticky="w", padx=4)
        dest = tk.Entry(frame, width=10); tk.Label(frame, text="Dest:").grid(row=0,column=2,sticky="e"); dest.grid(row=0,column=3,sticky="w", padx=4)
        travel_class = ttk.Combobox(frame, values=["Economy","Business","First"], width=10, state="readonly"); travel_class.set("Economy"); travel_class.grid(row=0,column=4, padx=6)
        trip_type = ttk.Combobox(frame, values=["Single way","Return"], width=12, state="readonly"); trip_type.set("Return"); trip_type.grid(row=0,column=5, padx=6)
        tk.Label(frame, text="CO2e (kg):").grid(row=1,column=0,sticky="e"); co2e = tk.Entry(frame, width=12); co2e.grid(row=1,column=1,sticky="w", padx=4)
        doc_var = tk.StringVar(); doc_entry = tk.Entry(frame, textvariable=doc_var, width=36, state="readonly"); doc_entry.grid(row=1,column=2,columnspan=3, padx=6)
        up = tk.Button(frame, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)); up.grid(row=1,column=5,padx=6)
        remove = tk.Button(frame, text="Remove", command=lambda f=frame: self._remove_flight_frame(f)); remove.grid(row=0,column=6,rowspan=2,padx=6)

        self.flight_rows.append({
            "frame": frame, "origin": origin, "destination": dest,
            "travel_class": travel_class, "trip_type": trip_type, "co2e": co2e, "doc_var": doc_var
        })

    def _remove_flight_frame(self, frame):
        for i, r in enumerate(self.flight_rows):
            if r["frame"] == frame:
                r["frame"].destroy()
                self.flight_rows.pop(i)
                return

    def _add_hotel_row(self):
        frame = tk.Frame(self.hotels_frame, bg=PAGE_BG, bd=1, relief="groove", padx=6, pady=6)
        frame.pack(fill="x", pady=4)
        country = tk.Entry(frame, width=12); tk.Label(frame, text="Country:").grid(row=0,column=0,sticky="e"); country.grid(row=0,column=1,sticky="w", padx=4)
        rooms = tk.Entry(frame, width=6); tk.Label(frame, text="Rooms:").grid(row=0,column=2,sticky="e"); rooms.grid(row=0,column=3,sticky="w", padx=4)
        nights = tk.Entry(frame, width=6); tk.Label(frame, text="Nights:").grid(row=0,column=4,sticky="e"); nights.grid(row=0,column=5,sticky="w", padx=4)
        factor = tk.Entry(frame, width=10); tk.Label(frame, text="Factor:").grid(row=1,column=0,sticky="e"); factor.grid(row=1,column=1,sticky="w", padx=4)
        co2e = tk.Entry(frame, width=12); tk.Label(frame, text="CO2e (kg):").grid(row=1,column=2,sticky="e"); co2e.grid(row=1,column=3,sticky="w", padx=4)
        doc_var = tk.StringVar(); doc_entry = tk.Entry(frame, textvariable=doc_var, width=36, state="readonly"); doc_entry.grid(row=1,column=4,columnspan=2,padx=6)
        up = tk.Button(frame, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)); up.grid(row=0,column=6,padx=6)
        remove = tk.Button(frame, text="Remove", command=lambda f=frame: self._remove_hotel_frame(f)); remove.grid(row=1,column=6,padx=6)

        self.hotel_rows.append({
            "frame": frame, "country": country, "rooms": rooms, "nights": nights, "factor": factor, "co2e": co2e, "doc_var": doc_var
        })

    def _remove_hotel_frame(self, frame):
        for i, r in enumerate(self.hotel_rows):
            if r["frame"] == frame:
                r["frame"].destroy()
                self.hotel_rows.pop(i)
                return

    def _add_vehicle_row(self):
        frame = tk.Frame(self.vehicles_frame, bg=PAGE_BG, bd=1, relief="groove", padx=6, pady=6)
        frame.pack(fill="x", pady=4)
        vehicle = tk.Entry(frame, width=12); tk.Label(frame, text="Vehicle:").grid(row=0,column=0,sticky="e"); vehicle.grid(row=0,column=1,sticky="w", padx=4)
        vtype = tk.Entry(frame, width=12); tk.Label(frame, text="Type:").grid(row=0,column=2,sticky="e"); vtype.grid(row=0,column=3,sticky="w", padx=4)
        fuel = tk.Entry(frame, width=10); tk.Label(frame, text="Fuel:").grid(row=0,column=4,sticky="e"); fuel.grid(row=0,column=5,sticky="w", padx=4)
        unit = tk.Entry(frame, width=10); tk.Label(frame, text="Unit:").grid(row=1,column=0,sticky="e"); unit.grid(row=1,column=1,sticky="w", padx=4)
        factor = tk.Entry(frame, width=10); tk.Label(frame, text="Factor:").grid(row=1,column=2,sticky="e"); factor.grid(row=1,column=3,sticky="w", padx=4)
        distance = tk.Entry(frame, width=12); tk.Label(frame, text="Distance:").grid(row=1,column=4,sticky="e"); distance.grid(row=1,column=5,sticky="w", padx=4)
        co2e = tk.Entry(frame, width=12); tk.Label(frame, text="CO2e (kg):").grid(row=2,column=0,sticky="e"); co2e.grid(row=2,column=1,sticky="w", padx=4)
        doc_var = tk.StringVar(); doc_entry = tk.Entry(frame, textvariable=doc_var, width=36, state="readonly"); doc_entry.grid(row=2,column=2,columnspan=3)
        up = tk.Button(frame, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)); up.grid(row=0,column=6,padx=6)
        remove = tk.Button(frame, text="Remove", command=lambda f=frame: self._remove_vehicle_frame(f)); remove.grid(row=2,column=6,padx=6)

        self.vehicle_rows.append({
            "frame": frame, "vehicle": vehicle, "vehicle_type": vtype, "fuel": fuel, "unit": unit, "factor": factor, "distance": distance, "co2e": co2e, "doc_var": doc_var
        })

    def _remove_vehicle_frame(self, frame):
        for i, r in enumerate(self.vehicle_rows):
            if r["frame"] == frame:
                r["frame"].destroy()
                self.vehicle_rows.pop(i)
                return

    # ---------- upload ----------
   # Replace the page-local _upload_file method with this:
    def _upload_file(self, doc_var, unit_getter=None, name="Unknown", etype="Document"):
        """
        Open file dialog, save document using central DocumentManagementSystem, 
        and set doc_var to returned file path.
        unit_getter: callable returning unit string (e.g. self.company_entry.get)
        name: emission name / section label
        etype: emission type / sub-type
        """
        # let user pick file
        fp = filedialog.askopenfilename(
            filetypes=[
                ("All files","*.*"),
                ("PDF","*.pdf"),
                ("Excel","*.xlsx;*.xls"),
                ("Images","*.png;*.jpg;*.jpeg")
            ], title="Select document"
        )
        if not fp:
            return
    
        # compute unit (company/unit) and date string to pass to save_document
        unit_name = ""
        if callable(unit_getter):
            try:
                unit_name = unit_getter().strip()
            except Exception:
                unit_name = ""
        else:
            # fallback to currently selected company combobox if available
            unit_name = getattr(self, "company_entry", None)
            if hasattr(unit_name, "get"):
                unit_name = unit_name.get().strip()
            else:
                unit_name = ""
    
        # entry date / current date string
        upload_date_str = getattr(self, "current_date_label", None)
        if upload_date_str and hasattr(upload_date_str, "cget"):
            upload_date = upload_date_str.cget("text")
        else:
            upload_date = datetime.now().strftime("%Y-%m-%d")
    
        # determine uploader (controller.email)
        uploader = getattr(self.controller, "email", "")
    
        # role string passed into save_document is decided inside helper, but keep a role arg for compatibility
        role = "Admin" if getattr(self.controller, "user_role", "").lower() == "admin" else "User"
    
        # Call central DocumentManagementSystem.save_document
        try:
            meta = DocumentManagementSystem.save_document(fp, unit_name, upload_date, name, etype, uploader, role)
            doc_var.set(meta["file_path"])
            messagebox.showinfo("File Saved", f"Saved to:\n{meta['file_path']}")
        except Exception as e:
            logging.exception("File upload/save failed")
            messagebox.showerror("Upload Error", f"Failed to save document: {e}")

    # ---------- clear ----------
    def clear_all(self):
        for r in list(self.flight_rows):
            r["frame"].destroy()
        self.flight_rows.clear()
        for r in list(self.hotel_rows):
            r["frame"].destroy()
        self.hotel_rows.clear()
        for r in list(self.vehicle_rows):
            r["frame"].destroy()
        self.vehicle_rows.clear()
        # add one blank of each
        self._add_flight_row(); self._add_hotel_row(); self._add_vehicle_row()

    # ---------- submit ----------
    def submit_all(self):
        email = getattr(self.controller, "email", "")
        if not email:
            messagebox.showwarning("Validation", "Login email missing.")
            return
        company_unit = self.company_cb.get().strip()
        if not company_unit or company_unit.upper() not in FIXED_COMPANIES:
            messagebox.showwarning("Validation", f"Company must be one of: {', '.join(FIXED_COMPANIES)}")
            return
        company_unit = company_unit.upper()
        month = self.month_cb.get().strip()
        if month not in MONTH_NAMES:
            messagebox.showwarning("Validation", "Please select a valid month.")
            return
        year = self.year_cb.get().strip()
        entry_date = datetime.now()

        rows_to_insert = []

        # flights
        for r in self.flight_rows:
            origin = r["origin"].get().strip()
            dest = r["destination"].get().strip()
            travel_class = r["travel_class"].get().strip()
            trip_type = r["trip_type"].get().strip()
            co2e_text = r["co2e"].get().strip()
            doc = r["doc_var"].get().strip()
            # skip empty rows
            if not (origin or dest or co2e_text):
                continue
            if co2e_text:
                try:
                    co2 = float(Decimal(co2e_text))
                except Exception:
                    messagebox.showerror("Validation", f"Invalid CO2 value for flight {origin}-{dest}")
                    return
            else:
                co2 = None
            # require document if value present
            if co2 is not None and not doc:
                messagebox.showerror("Validation", f"Document required for flight {origin}-{dest}")
                return
            rows_to_insert.append({
                "email": email, "entry_date": entry_date, "month": month, "year": year,
                "company_unit": company_unit, "category": "business travel", "section": "flight",
                "origin": origin, "destination": dest, "travel_class": travel_class, "trip_type": trip_type,
                "flight_co2e": co2, "document": doc
            })

        # hotels
        for r in self.hotel_rows:
            country = r["country"].get().strip()
            rooms = r["rooms"].get().strip()
            nights = r["nights"].get().strip()
            factor = r["factor"].get().strip()
            co2e_text = r["co2e"].get().strip()
            doc = r["doc_var"].get().strip()
            if not (country or rooms or co2e_text):
                continue
            try:
                rooms_v = int(rooms) if rooms else None
                nights_v = int(nights) if nights else None
                factor_v = float(Decimal(factor)) if factor else None
                co2_v = float(Decimal(co2e_text)) if co2e_text else None
            except Exception:
                messagebox.showerror("Validation", f"Invalid hotel numeric data for {country}")
                return
            if co2_v is not None and not doc:
                messagebox.showerror("Validation", f"Document required for hotel entry {country}")
                return
            rows_to_insert.append({
                "email": email, "entry_date": entry_date, "month": month, "year": year,
                "company_unit": company_unit, "category": "business travel", "section": "hotel",
                "country": country, "rooms": rooms_v, "nights": nights_v, "hotel_factor": factor_v, "hotel_co2e": co2_v,
                "document": doc
            })

        # vehicles
        for r in self.vehicle_rows:
            vehicle = r["vehicle"].get().strip()
            vtype = r["vehicle_type"].get().strip()
            fuel = r["fuel"].get().strip()
            unit = r["unit"].get().strip()
            factor = r["factor"].get().strip()
            distance = r["distance"].get().strip()
            co2e_text = r["co2e"].get().strip()
            doc = r["doc_var"].get().strip()
            if not (vehicle or distance or co2e_text):
                continue
            try:
                factor_v = float(Decimal(factor)) if factor else None
                distance_v = float(Decimal(distance)) if distance else None
                co2_v = float(Decimal(co2e_text)) if co2e_text else None
            except Exception:
                messagebox.showerror("Validation", f"Invalid numeric vehicle data for {vehicle}")
                return
            if co2_v is not None and not doc:
                messagebox.showerror("Validation", f"Document required for vehicle entry {vehicle}")
                return
            rows_to_insert.append({
                "email": email, "entry_date": entry_date, "month": month, "year": year,
                "company_unit": company_unit, "category": "business travel", "section": "vehicle",
                "vehicle": vehicle, "vehicle_type": vtype, "fuel": fuel, "unit": unit,
                "vehicle_factor": factor_v, "distance": distance_v, "vehicle_co2e": co2_v,
                "document": doc
            })

        if not rows_to_insert:
            messagebox.showinfo("Nothing to save", "No rows entered.")
            return

        try:
            save_business_travel_rows(rows_to_insert)
            messagebox.showinfo("Saved", f"Saved {len(rows_to_insert)} records.")
            self.clear_all()
            self.refresh_view()
        except Exception as e:
            logging.exception("Save error")
            messagebox.showerror("Save Error", str(e))

    # ---------- view/export/open ----------
    def refresh_view(self):
        self._apply_role_button_state()
        comp = self.view_company.get().strip()
        month = self.view_month.get().strip()
        year = self.view_year.get().strip()

        sql = "SELECT id, entry_date, month, year, company_unit, category, section, origin, destination, travel_class, trip_type, flight_co2e, country, rooms, nights, hotel_factor, hotel_co2e, vehicle, vehicle_type, fuel, unit, vehicle_factor, distance, vehicle_co2e, document, email FROM dbo.BusinessTravelRecords WHERE 1=1"
        params = []
        if comp:
            sql += " AND company_unit = ?"; params.append(comp)
        if month:
            sql += " AND month = ?"; params.append(month)
        if year:
            sql += " AND year = ?"; params.append(year)
        sql += " ORDER BY entry_date DESC, id DESC"

        try:
            conn = get_db_connection()
            if not conn:
                messagebox.showerror("DB Error", "DB connection not available.")
                return
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close(); conn.close()
        except Exception as e:
            logging.exception("DB fetch error")
            messagebox.showerror("DB Error", str(e))
            return

        for i in self.tree.get_children():
            self.tree.delete(i)
        for r in rows:
            vals = list(r)
            try:
                vals[1] = vals[1].strftime("%Y-%m-%d %H:%M:%S") if vals[1] else ""
            except Exception:
                vals[1] = str(vals[1])
            self.tree.insert("", "end", values=vals)

    def export_csv(self):
        if not self.tree.get_children():
            messagebox.showinfo("Export", "No data to export.")
            return
        fp = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files","*.csv")])
        if not fp:
            return
        cols = ("id","entry_date","month","year","company_unit","category","section","origin","destination","travel_class","trip_type","flight_co2e","country","rooms","nights","hotel_factor","hotel_co2e","vehicle","vehicle_type","fuel","unit","vehicle_factor","distance","vehicle_co2e","document","email")
        try:
            with open(fp, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(cols)
                for iid in self.tree.get_children():
                    writer.writerow(self.tree.item(iid)["values"])
            messagebox.showinfo("Exported", f"Exported {len(self.tree.get_children())} rows to {fp}")
        except Exception as e:
            logging.exception("Export error")
            messagebox.showerror("Export Error", str(e))

    def _on_tree_double_click(self, event):
        item_id = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not item_id:
            return
        values = self.tree.item(item_id, "values")
        try:
            doc_index = list(self.tree["columns"]).index("document")
        except ValueError:
            doc_index = None
        if doc_index is None:
            return
        clicked_col_index = int(col.replace("#","")) - 1
        if clicked_col_index == doc_index:
            doc_path = values[doc_index]
            if doc_path:
                self._open_file(doc_path)
            else:
                messagebox.showinfo("No Document", "No document stored for this row.")

    def _open_file(self, path):
        try:
            if os.name == "nt":
                os.startfile(path)
            else:
                if shutil.which("xdg-open"):
                    subprocess.Popen(["xdg-open", path])
                elif shutil.which("open"):
                    subprocess.Popen(["open", path])
                else:
                    messagebox.showinfo("Open File", f"File path:\n{path}")
        except Exception as e:
            logging.exception("Open error")
            messagebox.showerror("Open Error", str(e))

    # ---------- edit/delete ----------
    def _selected_row(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Please select a row first.")
            return None
        item = sel[0]
        vals = self.tree.item(item)["values"]
        cols = list(self.tree["columns"])
        return {cols[i]: vals[i] for i in range(len(cols))}

    def _user_is_allowed_modify(self):
        role = getattr(self.controller, "user_role", "") or ""
        return role.strip().lower() in ("admin", "manager")

    def edit_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to edit rows.")
            return
        row = self._selected_row()
        if not row:
            return
        self._open_edit_dialog(row)

    def delete_selected(self):
        if not self._user_is_allowed_modify():
            messagebox.showwarning("Permission", "You don't have permission to delete rows.")
            return
        row = self._selected_row()
        if not row:
            return
        if messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this record?"):
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                cur.execute("DELETE FROM dbo.BusinessTravelRecords WHERE id = ?", (int(row["id"]),))
                conn.commit(); cur.close(); conn.close()
                messagebox.showinfo("Deleted", "Record deleted.")
                self.refresh_view()
            except Exception as e:
                logging.exception("Delete error")
                messagebox.showerror("Delete Error", str(e))

    def _open_edit_dialog(self, row):
        dlg = tk.Toplevel(self)
        dlg.transient(self); dlg.grab_set(); dlg.title(f"Edit #{row['id']}")

        tk.Label(dlg, text="Company:").grid(row=0,column=0,padx=6,pady=6,sticky="e")
        company_cb = ttk.Combobox(dlg, values=FIXED_COMPANIES, width=20, state="readonly"); company_cb.grid(row=0,column=1); company_cb.set(row.get("company_unit",""))

        tk.Label(dlg, text="Month:").grid(row=1,column=0,padx=6,pady=6,sticky="e")
        month_cb = ttk.Combobox(dlg, values=MONTH_NAMES, width=20, state="readonly"); month_cb.grid(row=1,column=1); month_cb.set(row.get("month",""))

        tk.Label(dlg, text="Year:").grid(row=2,column=0,padx=6,pady=6,sticky="e")
        year_e = tk.Entry(dlg, width=12); year_e.grid(row=2,column=1); year_e.insert(0, row.get("year",""))

        tk.Label(dlg, text="Section:").grid(row=3,column=0,padx=6,pady=6,sticky="e")
        tk.Label(dlg, text=row.get("section","")).grid(row=3,column=1,sticky="w")

        tk.Label(dlg, text="Flight CO2e:").grid(row=4,column=0,padx=6,pady=6,sticky="e")
        flight_e = tk.Entry(dlg, width=20); flight_e.grid(row=4,column=1); flight_e.insert(0, row.get("flight_co2e","") or "")

        tk.Label(dlg, text="Hotel CO2e:").grid(row=5,column=0,padx=6,pady=6,sticky="e")
        hotel_e = tk.Entry(dlg, width=20); hotel_e.grid(row=5,column=1); hotel_e.insert(0, row.get("hotel_co2e","") or "")

        tk.Label(dlg, text="Vehicle CO2e:").grid(row=6,column=0,padx=6,pady=6,sticky="e")
        vehicle_e = tk.Entry(dlg, width=20); vehicle_e.grid(row=6,column=1); vehicle_e.insert(0, row.get("vehicle_co2e","") or "")

        tk.Label(dlg, text="Document:").grid(row=7,column=0,padx=6,pady=6,sticky="e")
        doc_var = tk.StringVar(value=row.get("document",""))
        tk.Entry(dlg, textvariable=doc_var, width=44, state="readonly").grid(row=7,column=1)
        tk.Button(dlg, text="Upload", command=lambda dv=doc_var: self._upload_file(dv)).grid(row=7,column=2,padx=6)

        def do_save():
            new_company = company_cb.get().strip().upper()
            new_month = month_cb.get().strip()
            new_year = year_e.get().strip()
            new_flight = flight_e.get().strip()
            new_hotel = hotel_e.get().strip()
            new_vehicle = vehicle_e.get().strip()
            new_doc = doc_var.get().strip()
            try:
                if new_flight != "": Decimal(new_flight)
                if new_hotel != "": Decimal(new_hotel)
                if new_vehicle != "": Decimal(new_vehicle)
            except Exception:
                messagebox.showerror("Validation", "CO2 fields must be numeric.")
                return
            try:
                conn = get_db_connection()
                if not conn:
                    messagebox.showerror("DB Error", "DB connection not available.")
                    return
                cur = conn.cursor()
                update_sql = """
                UPDATE dbo.BusinessTravelRecords
                SET company_unit = ?, month = ?, year = ?, flight_co2e = ?, hotel_co2e = ?, vehicle_co2e = ?, document = ?, updated_at = GETDATE()
                WHERE id = ?;
                """
                cur.execute(update_sql, (
                    new_company, new_month, new_year,
                    float(new_flight) if new_flight != "" else None,
                    float(new_hotel) if new_hotel != "" else None,
                    float(new_vehicle) if new_vehicle != "" else None,
                    new_doc, int(row["id"])
                ))
                conn.commit(); cur.close(); conn.close()
                messagebox.showinfo("Saved", "Record updated.")
                dlg.destroy(); self.refresh_view()
            except Exception as e:
                logging.exception("Update error")
                messagebox.showerror("Update Error", str(e))

        tk.Button(dlg, text="Save", bg=ACCENT, fg="white", command=do_save).grid(row=8,column=1,pady=10)
        tk.Button(dlg, text="Cancel", command=dlg.destroy).grid(row=8,column=2,pady=10)

    def _apply_role_button_state(self):
        role = getattr(self.controller, "user_role", "") or ""
        allowed = role.strip().lower() in ("admin", "manager")
        if allowed:
            self.btn_edit.config(state="normal")
            self.btn_delete.config(state="normal")
        else:
            self.btn_edit.config(state="disabled")
            self.btn_delete.config(state="disabled")

    def tkraise(self, aboveThis=None):
        super().tkraise(aboveThis)
        try:
            self._apply_role_button_state()
            self.refresh_view()
        except Exception:
            logging.exception("tkraise error (BusinessTravelPage)")

# ---------- DB helpers ----------
def ensure_business_travel_table_exists():
    create_sql = """
    IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[BusinessTravelRecords]') AND type in (N'U'))
    BEGIN
      CREATE TABLE [dbo].[BusinessTravelRecords](
        id INT IDENTITY(1,1) PRIMARY KEY,
        email NVARCHAR(255),
        entry_date DATETIME,
        month NVARCHAR(50),
        year NVARCHAR(10),
        company_unit NVARCHAR(255),
        category NVARCHAR(255),
        section NVARCHAR(50),
        origin NVARCHAR(100),
        destination NVARCHAR(100),
        travel_class NVARCHAR(50),
        trip_type NVARCHAR(50),
        flight_co2e NUMERIC(18,4),
        country NVARCHAR(100),
        rooms INT,
        nights INT,
        hotel_factor NUMERIC(18,6),
        hotel_co2e NUMERIC(18,4),
        vehicle NVARCHAR(100),
        vehicle_type NVARCHAR(100),
        fuel NVARCHAR(50),
        unit NVARCHAR(50),
        vehicle_factor NUMERIC(18,6),
        distance NUMERIC(18,4),
        vehicle_co2e NUMERIC(18,4),
        document NVARCHAR(500),
        created_at DATETIME DEFAULT GETDATE(),
        updated_at DATETIME DEFAULT GETDATE()
      );
    END
    """
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    cur.execute(create_sql)
    conn.commit(); cur.close(); conn.close()

def save_business_travel_rows(rows):
    ensure_business_travel_table_exists()
    conn = get_db_connection()
    if not conn:
        raise Exception("DB connection not available")
    cur = conn.cursor()
    insert_sql = """
    INSERT INTO dbo.BusinessTravelRecords
    (email, entry_date, month, year, company_unit, category, section,
     origin, destination, travel_class, trip_type, flight_co2e,
     country, rooms, nights, hotel_factor, hotel_co2e,
     vehicle, vehicle_type, fuel, unit, vehicle_factor, distance, vehicle_co2e,
     document, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, GETDATE(), GETDATE());
    """
    try:
        for r in rows:
            cur.execute(insert_sql, (
                r.get("email"),
                r.get("entry_date"),
                r.get("month"),
                r.get("year"),
                r.get("company_unit"),
                r.get("category"),
                r.get("section"),
                r.get("origin"),
                r.get("destination"),
                r.get("travel_class"),
                r.get("trip_type"),
                r.get("flight_co2e"),
                r.get("country"),
                r.get("rooms"),
                r.get("nights"),
                r.get("hotel_factor"),
                r.get("hotel_co2e"),
                r.get("vehicle"),
                r.get("vehicle_type"),
                r.get("fuel"),
                r.get("unit"),
                r.get("vehicle_factor"),
                r.get("distance"),
                r.get("vehicle_co2e"),
                r.get("document")
            ))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


# ---------------- EmissionDataPage ----------------
class EmissionDataPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self.sort_ascending = True
        self.main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        header_label = tk.Label(self.main_frame, text="RMX Joss Carbon Emission Tracking System",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,20,"bold"))
        header_label.pack(pady=10)

        header_card = create_card(self.main_frame)
        tk.Label(header_card, text="Emission Data Records", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,16,"bold")).pack(pady=10)
        self.user_label = tk.Label(header_card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12))
        self.user_label.pack(pady=5)

        filter_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        filter_frame.pack(pady=10)
        filters = [
            ("Company Unit:", "unit", ["All"]),
            ("Month:", "month", ["All","January","February","March","April","May","June",
                                  "July","August","September","October","November","December"]),
            ("Year:", "year", ["All"]),
            ("Category:", "emission_category", ["All"]),
            ("Name:", "emission_name", ["All"]),
            ("Type:", "emission_type", ["All"])
        ]
        self.filter_vars = {}
        self.filter_boxes = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=10)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            self.filter_boxes[key] = cb
            col += 2

        
        tk.Button(filter_frame, text="Apply Filters", command=self.apply_filters,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=10, pady=5).grid(row=0, column=col+2, padx=10)

        table_card = create_card(self.main_frame)
        cols = ("Gmail", "Entry Date", "Month", "Year", "Company Unit", "Emission Category",
                "Emission Name", "Emission Type", "Sub_Emission_Name", "Factor", "Value", "Total", "Remarks", "Document")
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=20)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=100)
        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        table_card.grid_columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.on_treeview_double_click)
        btn_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        for txt, cmd in [("Refresh", self.refresh_table),
                         ("Export to Excel", self.export_to_excel),
                         ("Go to Data Entry", lambda: controller.show_frame("DataEntryPage")),
                         ("Go to Analysis", lambda: controller.show_frame("AnalysisPage")),
                         ("Back to Home", lambda: controller.show_frame("HomePage"))]:
            bgc = PRIMARY_COLOR if txt != "Back to Home" else DANGER_COLOR
            btn = tk.Button(btn_frame, text=txt, command=cmd, bg=bgc, fg="white",
                            font=(FONT_FAMILY,12,"bold"), padx=15, pady=8)
            btn.pack(side="left", padx=5)
            add_hover(btn, bgc, PRIMARY_HOVER if bgc==PRIMARY_COLOR else DANGER_HOVER)

        self.refresh_table()

    

    def refresh_table(self, records=None):
        if records is None:
            if not emission_records or (time.time() - _last_load_time) > _cache_duration:
                load_emission_records()
            records = emission_records
        self.filtered_data = records[:]
        # Update filter dropdowns dynamically from current data (includes Scope 3)
        self._update_filter_options()
        self._display_data(self.filtered_data)

    def _update_filter_options(self):
        try:
            data = self.filtered_data if hasattr(self, 'filtered_data') and self.filtered_data else emission_records
            if not data:
                return
            units = sorted({r[4] for r in data if r[4]})
            years = sorted({str(r[3]) for r in data if r[3]})
            categories = sorted({r[5] for r in data if r[5]})
            names = sorted({r[6] for r in data if r[6]})
            types = sorted({r[7] for r in data if r[7]})
            if "unit" in self.filter_boxes:
                self.filter_boxes["unit"]["values"] = ["All"] + units
            if "year" in self.filter_boxes:
                self.filter_boxes["year"]["values"] = ["All"] + years
            if "emission_category" in self.filter_boxes:
                self.filter_boxes["emission_category"]["values"] = ["All"] + categories
            if "emission_name" in self.filter_boxes:
                self.filter_boxes["emission_name"]["values"] = ["All"] + names
            if "emission_type" in self.filter_boxes:
                self.filter_boxes["emission_type"]["values"] = ["All"] + types
        except Exception as _:
            return

    def export_to_excel(self):
        fp = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                          filetypes=[("Excel files","*.xlsx"),("All files","*.*")],
                                          title="Save as")
        if not fp:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Emission Data"
            headers = ("Gmail","Entry Date","Month","Year","Company Unit","Emission Category",
                       "Emission Name","Emission Type","Sub_Emission_Name","Factor","Value","Total","Remarks","Document")
            ws.append(headers)
            for rec in emission_records:
                ws.append(list(rec[:14]))
            wb.save(fp)
            messagebox.showinfo("Exported", f"Saved to:\n{fp}")
            logging.info("Exported to Excel.")
        except Exception as e:
            logging.error("Export error: " + str(e))
            messagebox.showerror("Error", str(e))
    def apply_filters(self):
        flts = self.filter_vars
        filtered = []
        for rec in emission_records:
            if ((flts["unit"].get()=="All" or rec[4]==flts["unit"].get()) and
                (flts["month"].get()=="All" or rec[2]==flts["month"].get()) and
                (flts["year"].get()=="All" or rec[3]==flts["year"].get()) and
                (flts["emission_category"].get()=="All" or rec[5]==flts["emission_category"].get()) and
                (flts["emission_name"].get()=="All" or rec[6]==flts["emission_name"].get()) and
                (flts["emission_type"].get()=="All" or rec[7]==flts["emission_type"].get())):
                filtered.append(rec)
        self.filtered_data = filtered
        self._display_data(self.filtered_data)

    def clear_filters(self):
        for var in self.filter_vars.values():
            var.set("All")
        self.filtered_data = emission_records[:]
        self._display_data(self.filtered_data)

    def on_treeview_double_click(self, event):
        col = int(self.tree.identify_column(event.x).replace("#",""))-1
        if col!=12:  # Document is now at index 12
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        doc = self.tree.item(item,"values")[12]
        if doc and os.path.exists(doc):
            try:
                os.startfile(doc)
            except Exception as e:
                messagebox.showerror("Error", f"Cannot open:\n{e}")
        else:
            messagebox.showerror("No File","Document not found.")
    
      
    def _display_data(self, data):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for rec in data:
            self.tree.insert("", tk.END, values=rec)

# ---------------- EditDialog ----------------
class EditDialog(tk.Toplevel):
    def __init__(self, parent_page, record, rec_index):
        super().__init__(parent_page)
        self.title("Edit Record")
        self.parent_page = parent_page
        self.rec_index = rec_index
        self.record = record
        
        # Define the fields and their corresponding indices in the record tuple
        fields = [
            ("Company Unit:", 4),
            ("Month:", 2),
            ("Year:", 3),
            ("Emission Category:", 5),
            ("Emission Name:", 6),
            ("Emission Type:", 7),
            ("Factor:", 8),
            ("Value:", 9),
            ("Remarks:", 11),
            ("Document:", 12)
        ]
        
        self.vars = []
        for i, (label, idx) in enumerate(fields):
            tk.Label(self, text=label).grid(row=i, column=0, padx=5, pady=5, sticky="e")
            var = tk.StringVar(value=record[idx])
            ent = tk.Entry(self, textvariable=var, width=40 if i>=8 else 20)
            if i==6:  # Factor field
                ent.config(state="readonly")
            ent.grid(row=i, column=1, padx=5, pady=5)
            self.vars.append(var)
            
        tk.Button(self, text="Save Changes", command=self.save_changes,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).grid(row=len(fields), column=0, columnspan=2, pady=10)

    def save_changes(self):
        try:
            # Get values from entry fields
            factor = float(self.vars[6].get() or 0.0)
            value = self.vars[7].get() or "0.0"
            total = update_total_value(factor, value)
            
            # Create updated record
            updated = (
                self.record[0],  # email
                self.record[1],  # entry_date
                self.vars[1].get(),  # month
                self.vars[2].get(),  # year
                self.vars[0].get(),  # company_unit
                self.vars[3].get(),  # emission_category
                self.vars[4].get(),  # emission_name
                self.vars[5].get(),  # emission_type
                str(factor),  # factor
                value,  # value
                total,  # total
                self.vars[8].get(),  # remarks
                self.vars[9].get(),  # document
                self.record[13]  # record_id
            )
            
            # Update database
            cfg = system_config["database"]["mssql"]
            conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
            if not conn:
                return
                
            try:
                cur = conn.cursor()
                update_sql = """
                UPDATE EmissionRecords_scope_1_2
                SET month = ?, year = ?, company_unit = ?, emission_category = ?,
                    emission_name = ?, emission_type = ?, factor = ?, value = ?,
                    total = ?, remarks = ?, document = ?
                WHERE record_id = ?
                """
                params = (
                    updated[2], updated[3], updated[4], updated[5],
                    updated[6], updated[7], updated[8], updated[9],
                    updated[10], updated[11], updated[12],
                    updated[13]
                )
                cur.execute(update_sql, params)
                conn.commit()
                
                # Update local list
                emission_records[self.rec_index] = updated
                
                messagebox.showinfo("Success", "Record updated successfully.")
                self.parent_page.refresh_table()
                self.destroy()
                
            except Exception as e:
                logging.error(f"Error updating record: {str(e)}")
                messagebox.showerror("Error", f"Failed to update record: {str(e)}")
            finally:
                conn.close()
                
        except Exception as e:
            logging.error(f"Error saving changes: {str(e)}")
            messagebox.showerror("Error", f"Failed to save changes: {str(e)}")

# ---------------- EditMasterDialog ----------------
class EditMasterDialog(tk.Toplevel):
    def __init__(self, parent_page, values):
        super().__init__(parent_page)
        self.parent_page = parent_page
        self.values = values
        self.original_values = values[:]  # Store original values for WHERE clause
        self.title("Edit Emission Master Record")
        self.geometry("500x400")
        self.resizable(False, False)
        self.transient(parent_page)
        self.grab_set()
        main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        tk.Label(main_frame, text="Edit Emission Master Record", 
                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,16,"bold")).pack(pady=10)
        form_frame = tk.Frame(main_frame, bg=BACKGROUND_COLOR)
        form_frame.pack(fill="x", pady=10)
        labels = ["Emission Category:", "Emission Name:", "Sub Emission Name:", "Emission Type:", "Unit:", "Factor:"]
        self.edit_vars = {}
        for i, label in enumerate(labels):
            tk.Label(form_frame, text=label, bg=BACKGROUND_COLOR, fg=TEXT_COLOR, 
                    font=(FONT_FAMILY,10)).grid(row=i, column=0, padx=5, pady=5, sticky="e")
            var = tk.StringVar(value=values[i] if i < len(values) else "")
            self.edit_vars[label] = var
            if label == "Factor:":
                entry = NumericEntry(form_frame, textvariable=var, width=25)
            else:
                entry = tk.Entry(form_frame, textvariable=var, width=25)
            entry.grid(row=i, column=1, padx=5, pady=5, sticky="w")
            add_focus_effect(entry)
        btn_frame = tk.Frame(main_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        tk.Button(btn_frame, text="Save Changes", command=self.save_changes,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=15, pady=5).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancel", command=self.destroy,
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), padx=15, pady=5).pack(side="left", padx=5)

    def save_changes(self):
        """Save changes to the master record (no ID, use original values in WHERE clause)"""
        try:
            emission_category = self.edit_vars["Emission Category:"].get().strip()
            emission_name = self.edit_vars["Emission Name:"].get().strip()
            sub_emission_name = self.edit_vars["Sub Emission Name:"].get().strip()
            emission_type = self.edit_vars["Emission Type:"].get().strip()
            unit = self.edit_vars["Unit:"].get().strip()
            factor_str = self.edit_vars["Factor:"].get().strip()
            if not all([emission_category, emission_name, emission_type, unit, factor_str]):
                messagebox.showerror("Error", "Please fill all required fields.")
                return
            try:
                factor = float(factor_str)
            except ValueError:
                messagebox.showerror("Error", "Factor must be a valid number.")
                return
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                UPDATE emission_master_data 
                SET Emission_Category = ?, Emission_Name = ?, Sub_Emission_Name = ?, 
                    Emission_Type = ?, Unit = ?, Factor = ?
                WHERE Emission_Category = ? AND Emission_Name = ? AND Sub_Emission_Name = ? AND 
                      Emission_Type = ? AND Unit = ?
            """, (emission_category, emission_name, sub_emission_name, 
                  emission_type, unit, factor, *self.original_values[:5]))
            conn.commit()
            messagebox.showinfo("Success", "Emission master record updated successfully.")
            self.parent_page.refresh_master_table()
            self.destroy()
        except Exception as e:
            logging.error(f"Error updating master record: {str(e)}")
            messagebox.showerror("Error", f"Failed to update record: {str(e)}")

# ---------------- DataEntryPage ----------------
class DataEntryPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self.fuel_file_vars = {}
        self.refrig_file_vars= {}
        self.elec_file_var  = tk.StringVar()

        self.main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        header_label = tk.Label(self.main_frame, text="RMX Joss Carbon Emission Tracking System",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,20,"bold"))
        header_label.pack(pady=10)

       
        # Create notebook for tabs
        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)

        # Tab 1: Data Entry
        self.entry_tab = ScrollableFrame(self.notebook)
        self.notebook.add(self.entry_tab, text="Emission Data Entry")

        # Tab 2: View Records
        self.view_tab = tk.Frame(self.notebook, bg=BACKGROUND_COLOR)
        self.notebook.add(self.view_tab, text="View Emission Records Scope 1 & 2")

        # Load emission factors and sub_emission_names from emission_master_data table
        self.fuel_types = []
        self.refrig_types = []
        self._load_emission_factors()

    def _load_emission_factors(self):
        """Load emission factors and sub_emission_names from emission_master_data table"""
        try:
            conn = get_db_connection()
            cursor = conn.cursor()
            
            # Load fuel types from emission_master_data
            cursor.execute("""
                SELECT Emission_Name, Emission_Type, Sub_Emission_Name, Unit, Factor 
                FROM emission_master_data 
                WHERE Emission_Category = 'Scope1' AND Emission_Name = 'Fuel'
                ORDER BY Emission_Type
            """)
            fuel_rows = cursor.fetchall()
            
            for row in fuel_rows:
                emission_name = row.Emission_Name if hasattr(row, 'Emission_Name') else row[0]
                emission_type = row.Emission_Type if hasattr(row, 'Emission_Type') else row[1]
                sub_emission_name = row.Sub_Emission_Name if hasattr(row, 'Sub_Emission_Name') else row[2]
                unit = row.Unit if hasattr(row, 'Unit') else row[3]
                factor = row.Factor if hasattr(row, 'Factor') else row[4]
                
                self.fuel_types.append({
                    "name": emission_type,
                    "sub_emission_name": sub_emission_name,
                    "unit": unit,
                    "factor": factor
                })
            
            # Load refrigerant types from emission_master_data
            cursor.execute("""
                SELECT Emission_Name, Emission_Type, Sub_Emission_Name, Unit, Factor 
                FROM emission_master_data 
                WHERE Emission_Category = 'Scope1' AND Emission_Name = 'Refrigerants'
                ORDER BY Emission_Type
            """)
            refrig_rows = cursor.fetchall()
            
            for row in refrig_rows:
                emission_name = row.Emission_Name if hasattr(row, 'Emission_Name') else row[0]
                emission_type = row.Emission_Type if hasattr(row, 'Emission_Type') else row[1]
                sub_emission_name = row.Sub_Emission_Name if hasattr(row, 'Sub_Emission_Name') else row[2]
                unit = row.Unit if hasattr(row, 'Unit') else row[3]
                factor = row.Factor if hasattr(row, 'Factor') else row[4]
                
                self.refrig_types.append({
                    "name": emission_type,
                    "sub_emission_name": sub_emission_name,
                    "unit": unit,
                    "factor": factor
                })
                
            # Load electricity factor from emission_master_data
            cursor.execute("""
                SELECT Factor, Sub_Emission_Name 
                FROM emission_master_data 
                WHERE Emission_Category = 'Scope2' AND Emission_Name = 'Electricity' AND Emission_Type = 'Electricity'
            """)
            elec_row = cursor.fetchone()
            if elec_row:
                self.elec_factor = elec_row.Factor if hasattr(elec_row, 'Factor') else elec_row[0]
                self.elec_sub_emission_name = elec_row.Sub_Emission_Name if hasattr(elec_row, 'Sub_Emission_Name') else elec_row[1]
            else:
                # Fallback to config if not found in database
                self.elec_factor = system_config["scope_factors"]["Electricity"]["Electricity"]
                self.elec_sub_emission_name = "Electricity"
                
            conn.close()
            
            # If no data found in database, fallback to config
            if not self.fuel_types:
                for fuel_name, fuel_factor in system_config["scope_factors"]["Fuel"].items():
                    fuel_unit = "scm" if fuel_name == "PNG" else ("kg" if fuel_name == "LPG" else "Liters")
                    self.fuel_types.append({
                        "name": fuel_name, 
                        "sub_emission_name": fuel_name,
                        "unit": fuel_unit, 
                        "factor": fuel_factor
                    })
                    
            if not self.refrig_types:
                for refrig_name, refrig_factor in system_config["scope_factors"]["Refrigerants"].items():
                    self.refrig_types.append({
                        "name": refrig_name,
                        "sub_emission_name": refrig_name,
                        "unit": "kg",
                        "factor": refrig_factor
                    })
                    
        except Exception as e:
            logging.error(f"Error loading emission factors: {str(e)}")
            # Fallback to config if database error
            for fuel_name, fuel_factor in system_config["scope_factors"]["Fuel"].items():
                fuel_unit = "scm" if fuel_name == "PNG" else ("kg" if fuel_name == "LPG" else "Liters")
                self.fuel_types.append({
                    "name": fuel_name,
                    "sub_emission_name": fuel_name,
                    "unit": fuel_unit,
                    "factor": fuel_factor
                })
            for refrig_name, refrig_factor in system_config["scope_factors"]["Refrigerants"].items():
                                 self.refrig_types.append({
                     "name": refrig_name,
                     "sub_emission_name": refrig_name,
                     "unit": "kg",
                     "factor": refrig_factor
                 })

        # Build the rest of the UI after loading emission factors
        self._build_scope_ui()
        
        # Build the view tab
        self.build_view_tab()

    def _build_scope_ui(self):
        """Build the scope 1 and scope 2 UI after emission factors are loaded"""
        # Top card with unit selection and date
        top_card = create_card(self.entry_tab.scrollable_frame)
        top_card.pack(fill="x", padx=10, pady=5)
        
        tk.Label(top_card, text="Choose Company Unit:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=0,padx=10,pady=10,sticky="w")
        self.unit_var = tk.StringVar()
        unit_dd = ttk.Combobox(top_card, textvariable=self.unit_var, state="readonly", width=12,
                               values=system_config["units"])
        unit_dd.grid(row=0,column=1,padx=10,pady=10)
        unit_dd.current(0)
        self.unit_var.trace('w', lambda *a: self.reset_input_fields())

        tk.Label(top_card, text="Month:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=2,padx=10,pady=10,sticky="w")
        self.month_var = tk.StringVar()
        mon_dd = ttk.Combobox(top_card, textvariable=self.month_var, state="readonly", width=12,
                              values=["January","February","March","April","May","June","July","August","September","October","November","December"])
        mon_dd.grid(row=0,column=3,padx=10,pady=10)
        mon_dd.current(0)

        tk.Label(top_card, text="Year:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=4,padx=10,pady=10,sticky="w")
        cur_year = datetime.now().year
        self.year_var = tk.StringVar(value=str(cur_year))
        yr_dd = ttk.Combobox(top_card, textvariable=self.year_var, state="readonly", width=10,
                             values=[str(y) for y in range(2020,2032)])
        yr_dd.grid(row=0,column=5,padx=10,pady=10)

        tk.Label(top_card, text="Current Date:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=6,padx=10,pady=10,sticky="w")
        self.current_date_label = tk.Label(top_card, text=datetime.now().strftime("%Y-%m-%d"),
                                           width=12, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10))
        self.current_date_label.grid(row=0,column=7,padx=10,pady=10)

        # Scope 1: Fuel & Refrigerants
        scope1_card = create_card(self.entry_tab.scrollable_frame, fill="both")
        tk.Label(scope1_card, text="Fuel & Refrigerant Entries", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,14,"bold")).pack(pady=10)
        container = tk.Frame(scope1_card, bg=CARD_COLOR)
        container.pack(padx=10,pady=10,fill="both")

        # Fuel Frame
        fuel_frame = tk.LabelFrame(container, text="Fuel Data", bg=CARD_COLOR, fg=TEXT_COLOR,
                                   font=(FONT_FAMILY,12,"bold"), padx=10, pady=10)
        fuel_frame.pack(side="left", fill="both", expand=True, padx=10,pady=10)
        headers = ["Type","Unit","Factor","Value","Total","Remarks","Upload Document"]
        for c,h in enumerate(headers):
            tk.Label(fuel_frame, text=h, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10,"bold")).grid(row=0,column=c,padx=8,pady=8)
        self.fuel_amount_vars  = {}
        self.fuel_total_labels = {}
        self.fuel_remarks_vars = {}
        for i,ft in enumerate(self.fuel_types, start=1):
            tk.Label(fuel_frame, text=ft["name"], bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=i,column=0,padx=8,pady=8)
            tk.Label(fuel_frame, text=ft["unit"], bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=i,column=1,padx=8,pady=8)
            fe = tk.Entry(fuel_frame, width=10, font=(FONT_FAMILY,10))
            fe.insert(0,str(ft["factor"]))
            fe.config(state="readonly", readonlybackground=CARD_COLOR, fg=TEXT_COLOR)
            fe.grid(row=i,column=2,padx=8,pady=8)
            val_var = tk.StringVar()
            self.fuel_amount_vars[ft["name"]] = val_var
            ne = NumericEntry(fuel_frame, textvariable=val_var, width=10, font=(FONT_FAMILY,10))
            ne.grid(row=i,column=3,padx=8,pady=8)
            add_focus_effect(ne)
            tl = tk.Label(fuel_frame, text="0.00", width=10, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10))
            tl.grid(row=i,column=4,padx=8,pady=8)
            self.fuel_total_labels[ft["name"]] = tl
            rem_var = tk.StringVar()
            self.fuel_remarks_vars[ft["name"]] = rem_var
            tk.Entry(fuel_frame, textvariable=rem_var, width=20).grid(row=i,column=5,padx=8,pady=8)
            fv = tk.StringVar()
            self.fuel_file_vars[ft["name"]] = fv
            btn = tk.Button(fuel_frame, text="Upload",
                            command=lambda var=fv, f=ft: upload_document(var,
                                                                         self.unit_var.get(),
                                                                         self.current_date_label.cget("text"),
                                                                         "Fuel", f["name"], self.controller.email),
                            bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10), relief="raised", bd=2, padx=10, pady=4)
            btn.grid(row=i,column=6,padx=8,pady=8)
            add_hover(btn, PRIMARY_COLOR, PRIMARY_HOVER)
            def cb_fuel(*a, name=ft["name"], fac=ft["factor"]):
                self.fuel_total_labels[name].config(text=update_total_value(fac, self.fuel_amount_vars[name].get()))
            val_var.trace("w", cb_fuel)

        # Refrigerants Frame
        refrig_frame = tk.LabelFrame(container, text="Refrigerants", bg=CARD_COLOR, fg=TEXT_COLOR,
                                     font=(FONT_FAMILY,12,"bold"), padx=10, pady=10)
        refrig_frame.pack(side="right", fill="both", expand=True, padx=10,pady=10)
        for c,h in enumerate(headers):
            tk.Label(refrig_frame, text=h, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10,"bold")).grid(row=0,column=c,padx=8,pady=8)
        self.refrig_amount_vars  = {}
        self.refrig_total_labels = {}
        self.refrig_remarks_vars = {}
        for i,rt in enumerate(self.refrig_types, start=1):
            tk.Label(refrig_frame, text=rt["name"], bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=i,column=0,padx=8,pady=8)
            tk.Label(refrig_frame, text=rt["unit"], bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=i,column=1,padx=8,pady=8)
            rvf = tk.StringVar(value=str(rt["factor"]))
            fe = tk.Entry(refrig_frame, textvariable=rvf, width=10, font=(FONT_FAMILY,10))
            fe.config(state="readonly", readonlybackground=CARD_COLOR, fg=TEXT_COLOR)
            fe.grid(row=i,column=2,padx=8,pady=8)
            val_var = tk.StringVar()
            self.refrig_amount_vars[rt["name"]] = val_var
            ne = NumericEntry(refrig_frame, textvariable=val_var, width=10, font=(FONT_FAMILY,10))
            ne.grid(row=i,column=3,padx=8,pady=8)
            add_focus_effect(ne)
            tl = tk.Label(refrig_frame, text="0.00", width=10, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10))
            tl.grid(row=i,column=4,padx=8,pady=8)
            self.refrig_total_labels[rt["name"]] = tl
            rem_var = tk.StringVar()
            self.refrig_remarks_vars[rt["name"]] = rem_var
            tk.Entry(refrig_frame, textvariable=rem_var, width=20).grid(row=i,column=5,padx=8,pady=8)
            fv = tk.StringVar()
            self.refrig_file_vars[rt["name"]] = fv
            btn = tk.Button(refrig_frame, text="Upload",
                            command=lambda var=fv, r=rt: upload_document(var,
                                                                         self.unit_var.get(),
                                                                         self.current_date_label.cget("text"),
                                                                         "Refrigerants", r["name"], self.controller.email),
                            bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10), relief="raised", bd=2, padx=10, pady=4)
            btn.grid(row=i,column=6,padx=8,pady=8)
            add_hover(btn, PRIMARY_COLOR, PRIMARY_HOVER)
            def cb_refrig(*a, name=rt["name"], fac_var=rvf):
                fac = float(fac_var.get()) if fac_var.get() else 0
                self.refrig_total_labels[name].config(text=update_total_value(fac, self.refrig_amount_vars[name].get()))
            val_var.trace("w", cb_refrig)

        # Scope 2: Electricity
        scope2_card = create_card(self.entry_tab.scrollable_frame)
        tk.Label(scope2_card, text=" Electricity Entries", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,14,"bold")).pack(pady=10)
        elec_frame = tk.LabelFrame(scope2_card, text="Electricity Data", bg=CARD_COLOR, fg=TEXT_COLOR,
                                   font=(FONT_FAMILY,12,"bold"), padx=10, pady=10)
        elec_frame.pack(fill="x", padx=10, pady=10)
        eheaders = ["Type","Unit","Factor","Value","Total","Remarks","Upload Document"]
        for c,h in enumerate(eheaders):
            tk.Label(elec_frame, text=h, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10,"bold")).grid(row=0,column=c,padx=8,pady=8)
        tk.Label(elec_frame, text="Electricity", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=1,column=0,padx=8,pady=8)
        tk.Label(elec_frame, text="kWh", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).grid(row=1,column=1,padx=8,pady=8)
        fe2 = tk.Entry(elec_frame, width=10, font=(FONT_FAMILY,10))
        fe2.insert(0,str(self.elec_factor))
        fe2.config(state="readonly", readonlybackground=CARD_COLOR, fg=TEXT_COLOR)
        fe2.grid(row=1,column=2,padx=8,pady=8)
        self.elec_amount_var = tk.StringVar()
        ne2 = NumericEntry(elec_frame, textvariable=self.elec_amount_var, width=10, font=(FONT_FAMILY,10))
        ne2.grid(row=1,column=3,padx=8,pady=8)
        add_focus_effect(ne2)
        elec_total_label = tk.Label(elec_frame, text="0.00", width=10, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10))
        elec_total_label.grid(row=1,column=4,padx=8,pady=8)
        def cb_elec(*a):
            elec_total_label.config(text=update_total_value(self.elec_factor, self.elec_amount_var.get()))
        self.elec_amount_var.trace("w", cb_elec)
        self.elec_remarks_var = tk.StringVar()
        tk.Entry(elec_frame, textvariable=self.elec_remarks_var, width=20).grid(row=1,column=5,padx=8,pady=8)
        btn_elec = tk.Button(elec_frame, text="Upload",
                             command=lambda var=self.elec_file_var: upload_document(var,
                                                                                   self.unit_var.get(),
                                                                                   self.current_date_label.cget("text"),
                                                                                   "Electricity","Electricity",self.controller.email),
                             bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10),
                             relief="raised", bd=2, padx=10, pady=4)
        btn_elec.grid(row=1,column=6,padx=8,pady=8)
        add_hover(btn_elec, PRIMARY_COLOR, PRIMARY_HOVER)



        btn_frame = tk.Frame(self.entry_tab.scrollable_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        tk.Button(btn_frame, text="Submit", command=self.submit_data_handler, bg=PRIMARY_COLOR, fg="white",
                  font=(FONT_FAMILY,12,"bold"), relief="raised", bd=2, padx=20, pady=10).pack(side="left", padx=10)
        tk.Button(btn_frame, text="Go to Emission Data", command=lambda: self.controller.show_frame("EmissionDataPage"),
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), relief="raised", bd=2, padx=20, pady=10).pack(side="left", padx=10)
        tk.Button(btn_frame, text="Back to Home", command=lambda: self.controller.show_frame("HomePage"),
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), relief="raised", bd=2, padx=20, pady=10).pack(side="left", padx=10)
    

    def reset_input_fields(self):
        for k in self.fuel_file_vars:   self.fuel_file_vars[k].set("")
        for k in self.refrig_file_vars: self.refrig_file_vars[k].set("")
        self.elec_file_var.set("")
        for k in self.fuel_amount_vars: self.fuel_amount_vars[k].set("")
        for k in self.fuel_total_labels: self.fuel_total_labels[k].config(text="0.00")
        for k in self.fuel_remarks_vars: self.fuel_remarks_vars[k].set("")
        for k in self.refrig_amount_vars: self.refrig_amount_vars[k].set("")
        for k in self.refrig_total_labels: self.refrig_total_labels[k].config(text="0.00")
        for k in self.refrig_remarks_vars: self.refrig_remarks_vars[k].set("")
        self.elec_amount_var.set("")
        self.elec_remarks_var.set("")

    def build_view_tab(self):
        # Filters frame
        filter_frame = tk.Frame(self.view_tab, bg=BACKGROUND_COLOR)
        filter_frame.pack(fill="x", padx=10, pady=5)

        # Filter dropdowns
        filters = [
            ("Company Unit:", "unit", ["All", "2B-4", "B-37","C-49", "C-91"]),
            ("Month:", "month", ["All", "January", "February", "March", "April", "May", "June",
                               "July", "August", "September", "October", "November", "December"]),
            ("Year:", "year", ["All"] + [str(y) for y in range(2020, 2031)])
        ]
        
        self.filter_vars = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR,
                     font=(FONT_FAMILY,10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=10)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            col += 2

        # Action buttons
        btn_frame = tk.Frame(filter_frame, bg=BACKGROUND_COLOR)
        btn_frame.grid(row=0, column=col, columnspan=3, padx=5)

        self.btn_edit = tk.Button(btn_frame, text="Edit Selected", command=self.edit_record,
                                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                                  padx=10, pady=5)
        self.btn_edit.pack(side="left", padx=5)
        add_hover(self.btn_edit, PRIMARY_COLOR, PRIMARY_HOVER)

        self.btn_delete = tk.Button(btn_frame, text="Delete Selected",
                                    command=self.delete_record, bg=DANGER_COLOR, fg="white",
                                    font=(FONT_FAMILY,10,"bold"), padx=10, pady=5)
        self.btn_delete.pack(side="left", padx=5)
        add_hover(self.btn_delete, DANGER_COLOR, DANGER_HOVER)

        self.btn_refresh = tk.Button(btn_frame, text="Refresh", command=self.refresh_table,
                                    bg=SUCCESS_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                                    padx=10, pady=5)
        self.btn_refresh.pack(side="left", padx=5)
        add_hover(self.btn_refresh, SUCCESS_COLOR, SUCCESS_HOVER)

        # Apply filters button
        self.btn_apply = tk.Button(btn_frame, text="Apply Filters", command=self.apply_filters,
                                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                                  padx=10, pady=5)
        self.btn_apply.pack(side="left", padx=5)
        add_hover(self.btn_apply, PRIMARY_COLOR, PRIMARY_HOVER)
        
        tk.Button(btn_frame, text="Back to Home", command=lambda: self.controller.show_frame("HomePage"),
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"), relief="raised", bd=2, padx=10, pady=5).pack(side="left", padx=10)
        
        # Data table with scrollbars
        table_frame = tk.Frame(self.view_tab, bg=BACKGROUND_COLOR)
        table_frame.pack(fill="both", expand=True, padx=10, pady=5)

        # Treeview with scrollbars
        columns = ("Email", "Entry Date", "Month", "Year", "Unit", "Category", 
                  "Emission Name", "Emission Type", "Sub Emission", "Factor", 
                  "Value", "Total", "Remarks", "Document")
        
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=15)
        
        # Configure column headings and widths
        column_widths = [120, 100, 80, 60, 80, 100, 120, 120, 120, 80, 80, 80, 150, 150]
        for i, (col, width) in enumerate(zip(columns, column_widths)):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, minwidth=80)

        # Scrollbars
        v_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        h_scrollbar = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        # Grid layout
        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scrollbar.grid(row=0, column=1, sticky="ns")
        h_scrollbar.grid(row=1, column=0, sticky="ew")
        
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        # Bind events
        
        self.tree.bind("<Button-1>", self.on_treeview_click)
        
        # Load initial data
        self.refresh_table()


    def on_treeview_click(self, event):
        """Handle single click on treeview item - check if document column was clicked"""
        item = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        
        if item and column:
            # Get the column index (column is returned as '#1', '#2', etc.)
            col_index = int(column[1:]) - 1  # Convert '#1' to 0, '#2' to 1, etc.
            
            # Document column is the last column (index 13)
            if col_index == 13:  # Document column
                values = self.tree.item(item, "values")
                if values and values[13]:  # If document path exists
                    self.open_document(values[13])

    def open_document(self, document_path):
        """Open the document file"""
        try:
            if document_path and os.path.exists(document_path):
                # Use os.startfile on Windows to open the file with default application
                os.startfile(document_path)
            else:
                messagebox.showwarning("File Not Found", f"Document file not found:\n{document_path}")
        except Exception as e:
            logging.error(f"Error opening document: {str(e)}")
            messagebox.showerror("Error", f"Failed to open document:\n{str(e)}")

    def apply_filters(self):
        cfg = system_config["database"]["mssql"]
        conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
        if not conn:
            return
        try:
            cur = conn.cursor()
            
            # Build WHERE clause based on filters
            where_conditions = []
            params = []
            
            unit_filter = self.filter_vars["unit"].get()
            if unit_filter != "All":
                where_conditions.append("company_unit = ?")
                params.append(unit_filter)
            
            month_filter = self.filter_vars["month"].get()
            if month_filter != "All":
                where_conditions.append("month = ?")
                params.append(month_filter)
            
            year_filter = self.filter_vars["year"].get()
            if year_filter != "All":
                where_conditions.append("year = ?")
                params.append(year_filter)
            
            where_clause = ""
            if where_conditions:
                where_clause = "WHERE " + " AND ".join(where_conditions)
            
            sql = f"""
            SELECT email, entry_date, month, year, company_unit, emission_category,
                   emission_name, emission_type, sub_emission_name, factor, value, total, remarks, document
            FROM EmissionRecords_scope_1_2
            {where_clause}
            ORDER BY entry_date DESC, year DESC
            """
            
            cur.execute(sql, params)
            rows = cur.fetchall()
            
            # Clear existing items
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            # Insert filtered data
            for row in rows:
                row_list = list(row)
                # Convert date fields to string
                for idx in [1]:  # entry_date
                    if hasattr(row_list[idx], 'strftime'):
                        row_list[idx] = row_list[idx].strftime("%Y-%m-%d")
                
                self.tree.insert("", "end", values=row_list)
        except Exception as e:
            logging.error("Error filtering emission data: " + str(e))
            messagebox.showerror("Error", f"Failed to filter data: {str(e)}")
        finally:
            conn.close()

    def refresh_table(self):
        cfg = system_config["database"]["mssql"]
        conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
        if not conn:
            return
        try:
            cur = conn.cursor()
            sql = """
            SELECT email, entry_date, month, year, company_unit, emission_category,
                   emission_name, emission_type, sub_emission_name, factor, value, total, remarks, document
            FROM EmissionRecords_scope_1_2
            ORDER BY entry_date DESC, year DESC
            """
            cur.execute(sql)
            rows = cur.fetchall()
            for item in self.tree.get_children():
                self.tree.delete(item)
            for row in rows:
                # Convert all date/datetime fields to string
                row_list = list(row)
                # entry_date (index 1) may be date/datetime
                for idx in [1]:
                    if hasattr(row_list[idx], 'strftime'):
                        row_list[idx] = row_list[idx].strftime("%Y-%m-%d")
                self.tree.insert("", "end", values=row_list)
        except Exception as e:
            logging.error("Error refreshing emission data: " + str(e))

        finally:
            conn.close()

    def edit_record(self):
        """Edit selected emission record"""
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("No Selection", "Please select a record to edit.")
            return
        
        # Check permissions
        if self.controller.user_role not in ["Admin", "Manager"]:
            messagebox.showerror("Permission Denied", "You don't have permission to edit records.")
            return
        
        item = selected_items[0]
        values = self.tree.item(item, "values")
        
        if values:
            dialog = EditEmissionDialog(self, values)
            dialog.grab_set()
            self.wait_window(dialog)

    def delete_record(self):
        """Delete selected emission record"""
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("No Selection", "Please select a record to delete.")
            return
        
        # Check permissions
        if self.controller.user_role not in ["Admin", "Manager"]:
            messagebox.showerror("Permission Denied", "Only Admin users can delete records.")
            return
        
        if messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?"):
            item = selected_items[0]
            values = self.tree.item(item, "values")
            
            if values:
                try:
                    cfg = system_config["database"]["mssql"]
                    conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
                    if conn:
                        cur = conn.cursor()
                        # Delete based on unique combination of fields
                        delete_sql = """
                        DELETE FROM EmissionRecords_scope_1_2 
                        WHERE email = ? AND entry_date = ? AND month = ? AND year = ? 
                        AND company_unit = ? AND emission_category = ? AND emission_name = ? 
                        AND emission_type = ? AND factor = ? AND value = ? AND total = ?
                        """
                        cur.execute(delete_sql, (
                            values[0], values[1], values[2], values[3], values[4],
                            values[5], values[6], values[7], values[9], values[10], values[11]
                        ))
                        conn.commit()
                        conn.close()
                        
                        messagebox.showinfo("Success", "Record deleted successfully.")
                        self.refresh_table()
                except Exception as e:
                    logging.error(f"Error deleting record: {str(e)}")
                    messagebox.showerror("Error", f"Failed to delete record: {str(e)}")

    def submit_data_handler(self):
        try:
            unit = self.unit_var.get().strip()
            month= self.month_var.get().strip()
            year = self.year_var.get().strip()
            entry_date = self.current_date_label.cget("text")
            user_email = self.controller.email
            if not (unit and month and year and entry_date):
                messagebox.showerror("Mandatory Fields Missing","Please fill out all common fields.")
                return
            
            # Check for duplicate entries (same unit, month, year)
            # Use cached data if available, otherwise load
            if not emission_records or (time.time() - _last_load_time) > _cache_duration:
                load_emission_records()
            for record in emission_records:
                if record[4] == unit and record[2] == month and record[3] == year:
                    messagebox.showerror("Duplicate Entry", 
                                       f"An entry already exists for Unit: {unit}, Month: {month}, Year: {year}. "
                                       "Please use a different combination or edit the existing entry.")
                    return
            
            for name,var in self.fuel_amount_vars.items():
                if var.get().strip() and not self.fuel_file_vars[name].get():
                    messagebox.showerror("Document Missing",f"Please upload document for fuel '{name}'.")
                    return
            for name,var in self.refrig_amount_vars.items():
                if var.get().strip() and not self.refrig_file_vars[name].get():
                    messagebox.showerror("Document Missing",f"Please upload document for refrigerant '{name}'.")
                    return
            if self.elec_amount_var.get().strip() and not self.elec_file_var.get():
                messagebox.showerror("Document Missing","Please upload document for Electricity.")
                return

            global record_id_counter
            new_records = []

            for ft in self.fuel_types:
                val = self.fuel_amount_vars[ft["name"]].get().strip()
                if val:
                    tot = self.fuel_total_labels[ft["name"]].cget("text")
                    rem = self.fuel_remarks_vars[ft["name"]].get().strip()
                    fp  = self.fuel_file_vars[ft["name"]].get()
                    rec = (
                        user_email, entry_date, month, year, unit,
                        "Scope1","Fuel",ft["name"], ft["sub_emission_name"],  # sub_emission_name from database
                        str(ft["factor"]), val, tot,
                        rem, fp, record_id_counter
                    )
                    record_id_counter += 1
                    new_records.append(rec)

            for rt in self.refrig_types:
                val = self.refrig_amount_vars[rt["name"]].get().strip()
                if val:
                    tot = self.refrig_total_labels[rt["name"]].cget("text")
                    rem = self.refrig_remarks_vars[rt["name"]].get().strip()
                    fp  = self.refrig_file_vars[rt["name"]].get()
                    rec = (
                        user_email, entry_date, month, year, unit,
                        "Scope1","Refrigerants",rt["name"], rt["sub_emission_name"],  # sub_emission_name from database
                        str(rt["factor"]), val, tot,
                        rem, fp, record_id_counter
                    )
                    record_id_counter += 1
                    new_records.append(rec)

            val = self.elec_amount_var.get().strip()
            if val:
                tot = update_total_value(self.elec_factor, val)
                rem = self.elec_remarks_var.get().strip()
                fp  = self.elec_file_var.get()
                rec = (
                    user_email, entry_date, month, year, unit,
                    "Scope2","Electricity","Electricity", self.elec_sub_emission_name,  # sub_emission_name from database
                    str(self.elec_factor), val, tot,
                    rem, fp, record_id_counter
                )
                record_id_counter += 1
                new_records.append(rec)

            if not new_records:
                messagebox.showwarning("No Data","Enter some values before submitting.")
                return

            emission_records.extend(new_records)
            save_emission_records()
            # Don't reload immediately after save - just invalidate cache
            messagebox.showinfo("Data Submitted","Data submitted successfully!")
            self.reset_input_fields()
            if "EmissionDataPage" in self.controller.frames:
                self.controller.frames["EmissionDataPage"].refresh_table()

        except Exception as e:
            logging.error("Submission Error: " + str(e))
            messagebox.showerror("Submission Error", f"An error occurred: {e}")

class EditEmissionDialog(tk.Toplevel):
    def __init__(self, parent_page, values):
        super().__init__(parent_page)
        self.title("Edit Emission Record")
        self.parent_page = parent_page
        self.values = values

        # Create form
        form_frame = tk.Frame(self)
        form_frame.pack(padx=10, pady=10)

        # Labels and entries
        labels = ["Email:", "Entry Date:", "Month:", "Year:", "Unit:", "Category:",
                 "Emission Name:", "Emission Type:", "Sub Emission:", "Factor:", 
                 "Value:", "Total:", "Remarks:", "Document:"]
        
        self.email_var = tk.StringVar(value=values[0])
        self.entry_date_var = tk.StringVar(value=values[1])
        self.month_var = tk.StringVar(value=values[2])
        self.year_var = tk.StringVar(value=values[3])
        self.unit_var = tk.StringVar(value=values[4])
        self.category_var = tk.StringVar(value=values[5])
        self.emission_name_var = tk.StringVar(value=values[6])
        self.emission_type_var = tk.StringVar(value=values[7])
        self.sub_emission_var = tk.StringVar(value=values[8])
        self.factor_var = tk.StringVar(value=values[9])
        self.value_var = tk.StringVar(value=values[10])
        self.total_var = tk.StringVar(value=values[11])
        self.remarks_var = tk.StringVar(value=values[12])
        self.document_var = tk.StringVar(value=values[13])
        
        # Create form fields
        for i, label in enumerate(labels):
            tk.Label(form_frame, text=label).grid(row=i, column=0, padx=5, pady=5, sticky="e")
            
            if i == 0:  # Email (read-only)
                tk.Entry(form_frame, textvariable=self.email_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 1:  # Entry Date (read-only)
                tk.Entry(form_frame, textvariable=self.entry_date_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 2:  # Month (dropdown)
                month_combo = ttk.Combobox(form_frame, textvariable=self.month_var, state="readonly", width=27,
                                          values=["January","February","March","April","May","June",
                                                "July","August","September","October","November","December"])
                month_combo.grid(row=i, column=1, padx=5, pady=5)
            elif i == 3:  # Year (dropdown)
                year_combo = ttk.Combobox(form_frame, textvariable=self.year_var, state="readonly", width=27,
                                         values=[str(y) for y in range(2020, 2031)])
                year_combo.grid(row=i, column=1, padx=5, pady=5)
            elif i == 4:  # Unit (dropdown)
                unit_combo = ttk.Combobox(form_frame, textvariable=self.unit_var, state="readonly", width=27,
                                         values=system_config["units"])
                unit_combo.grid(row=i, column=1, padx=5, pady=5)
            elif i == 5:  # Category (read-only)
                tk.Entry(form_frame, textvariable=self.category_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 6:  # Emission Name (read-only)
                tk.Entry(form_frame, textvariable=self.emission_name_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 7:  # Emission Type (read-only)
                tk.Entry(form_frame, textvariable=self.emission_type_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 8:  # Sub Emission (read-only)
                tk.Entry(form_frame, textvariable=self.sub_emission_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 9:  # Factor (read-only)
                tk.Entry(form_frame, textvariable=self.factor_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 10:  # Value (editable)
                entry = NumericEntry(form_frame, textvariable=self.value_var, width=30)
                entry.grid(row=i, column=1, padx=5, pady=5)
                entry.bind('<KeyRelease>', self.update_total)
            elif i == 11:  # Total (read-only)
                tk.Entry(form_frame, textvariable=self.total_var, width=30, state='readonly').grid(row=i, column=1, padx=5, pady=5)
            elif i == 12:  # Remarks (editable)
                tk.Entry(form_frame, textvariable=self.remarks_var, width=30).grid(row=i, column=1, padx=5, pady=5)
            elif i == 13:  # Document (editable with upload button)
                doc_frame = tk.Frame(form_frame)
                doc_frame.grid(row=i, column=1, padx=5, pady=5, sticky="w")
                tk.Entry(doc_frame, textvariable=self.document_var, width=20).pack(side="left")
                tk.Button(doc_frame, text="Upload", command=self.upload_document,
                          bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10)).pack(side="left", padx=5)

        # Save button
        tk.Button(form_frame, text="Save Changes", command=self.save_changes,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).grid(row=len(labels), column=0, columnspan=2, pady=10)

    def update_total(self, *args):
        """Update the Total field based on Factor and Value"""
        try:
            factor = float(self.factor_var.get()) if self.factor_var.get() else 0
            value = float(self.value_var.get()) if self.value_var.get() else 0
            total = factor * value
            self.total_var.set(f"{total:.4f}")
        except ValueError:
            self.total_var.set("0.0000")

    def upload_document(self):
        """Handle document upload"""
        file_path = filedialog.askopenfilename(
            title="Select Document",
            filetypes=[("All files", "*.*"), ("PDF files", "*.pdf"), ("Word documents", "*.docx"), ("Excel files", "*.xlsx")]
        )
        if file_path:
            self.document_var.set(file_path)

    def save_changes(self):
        """Save the edited record"""
        try:
            cfg = system_config["database"]["mssql"]
            conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
            if not conn:
                messagebox.showerror("Database Error", "Failed to connect to database.")
                return
            
            cur = conn.cursor()
            
            # Update the record
            update_sql = """
            UPDATE EmissionRecords_scope_1_2 
            SET month = ?, year = ?, company_unit = ?, value = ?, total = ?, remarks = ?, document = ?
            WHERE email = ? AND entry_date = ? AND month = ? AND year = ? 
            AND company_unit = ? AND emission_category = ? AND emission_name = ? 
            AND emission_type = ? AND factor = ? AND value = ? AND total = ?
            """
            
            cur.execute(update_sql, (
                self.month_var.get(), self.year_var.get(), self.unit_var.get(),
                self.value_var.get(), self.total_var.get(), self.remarks_var.get(), self.document_var.get(),
                # Original values for WHERE clause
                self.values[0], self.values[1], self.values[2], self.values[3],
                self.values[4], self.values[5], self.values[6], self.values[7],
                self.values[9], self.values[10], self.values[11]
            ))
            
            conn.commit()
            conn.close()
            
            messagebox.showinfo("Success", "Record updated successfully.")
            self.parent_page.refresh_table()
            self.destroy()
            
        except Exception as e:
            logging.error(f"Error updating emission record: {str(e)}")
            messagebox.showerror("Error", f"Failed to update record: {str(e)}")

#-------------------------------------------
# Scope3Page - mirrors DataEntryPage front-end but for Scope 3 only
class Scope3Page(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller

        # ========= MAIN CENTER CARD CONTAINER =========
        self.main_card = tk.Frame(self, bg=CARD_COLOR, bd=2, relief="groove")
        self.main_card.place(relx=0.5, rely=0.5, anchor="center")  # full centering

        # -----------------------------------------
        #        TITLE
        # -----------------------------------------
        tk.Label(
            self.main_card,
            text="Scope 3 Data Entry",
            bg=CARD_COLOR,
            fg=TEXT_COLOR,
            font=(FONT_FAMILY, 20, "bold")
        ).pack(pady=(20, 30))

     
        top_row = tk.Frame(self.main_card, bg=CARD_COLOR)
        top_row.pack(pady=(0, 50))
        
        # -----------------------------------------
        #        CATEGORY BUTTON CARD
        # -----------------------------------------
        
     

        button_frame = tk.Frame(self.main_card, bg=CARD_COLOR)
        button_frame.pack()

        categories = [
            ("Purchased Goods and Services", "PurchaseGoodsAndServicesPage"),
            ("Capital Goods", None),
            ("Fuel- and Energy-Related Activities", None),
            ("Upstream Transportation and Distribution", None),
            ("Waste Generated in Operations", None),
            ("Business Travel", "BusinessTravelPage"),
            ("Employee Commuting", "EmployeeCommutePage")
        ]

        # 2-column layout centered
        for i, (label, target) in enumerate(categories):
            def not_ready(l=label):
                messagebox.showinfo("Coming Soon", f"'{l}' page is not implemented yet.")

            cmd = (lambda t=target: controller.show_frame(t)) if target else not_ready

            btn = tk.Button(
                button_frame,
                text=label,
                bg=PRIMARY_COLOR,
                fg="white",
                font=(FONT_FAMILY, 11),
                padx=12, pady=8,
                width=32,
                command=cmd
            )
            btn.grid(row=i // 2, column=i % 2, padx=10, pady=8)
            add_hover(btn, PRIMARY_COLOR, PRIMARY_HOVER)

        # -----------------------------------------
        #   NAVIGATION BUTTONS (CENTERED)
        # -----------------------------------------
        nav_frame = tk.Frame(self.main_card, bg=CARD_COLOR)
        nav_frame.pack(pady=(40, 30))

        tk.Button(
            nav_frame, text="Go to Emission Data",
            bg=PRIMARY_COLOR, fg="white",
            font=(FONT_FAMILY, 12, "bold"),
            padx=20, pady=8,
            command=lambda: controller.show_frame("EmissionDataPage")
        ).grid(row=0, column=0, padx=10)

        tk.Button(
            nav_frame, text="Back to Home",
            bg=DANGER_COLOR, fg="white",
            font=(FONT_FAMILY, 12, "bold"),
            padx=20, pady=8,
            command=lambda: controller.show_frame("HomePage")
        ).grid(row=0, column=1, padx=10)

        # Resize card dynamically when window resizes
        self.bind("<Configure>", self.center_card)

    # keep card centered on resize
    def center_card(self, event=None):
        self.main_card.update_idletasks()
        w = self.main_card.winfo_width()
        h = self.main_card.winfo_height()
        self.main_card.place(relx=0.5, rely=0.5, anchor="center")


# ---------------- LoginPage ----------------
class LoginPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        frame = tk.Frame(self, bg=CARD_COLOR, bd=1, relief="groove")
        frame.place(relx=0.5, rely=0.5, anchor="center", width=300, height=250)
        tk.Label(frame, text="Login to RMX Joss System", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,14,"bold")).pack(pady=10)
        tk.Label(frame, text="Email:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).pack(pady=5)
        self.email_entry = tk.Entry(frame, width=30)
        self.email_entry.pack(pady=5)
        tk.Label(frame, text="Password:", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10)).pack(pady=5)
        self.password_entry = tk.Entry(frame, show="*", width=30)
        self.password_entry.pack(pady=5)
        self.password_entry.bind('<Return>', lambda e: btn_login.invoke())
        btn_login = tk.Button(frame, text="Login", command=self.login, bg=PRIMARY_COLOR, fg="white",
                              font=(FONT_FAMILY,10,"bold"))
        btn_login.pack(pady=10)
        add_hover(btn_login, PRIMARY_COLOR, PRIMARY_HOVER)
        
        

    def login(self):
        email = self.email_entry.get().strip()
        pwd   = self.password_entry.get().strip()
        
        # Authenticate against database
        user_info = authenticate_user(email, pwd)
        if user_info:
            logging.info(f"User {email} logged in as {user_info['role']}.")
            self.controller.email = email
            self.controller.user_role = user_info['role']
            self.controller.user_company_unit = user_info['company_unit']
            self.controller.show_frame("HomePage")
            return
        
        messagebox.showerror("Login Failed","Invalid credentials.")

    def reset(self):
        self.email_entry.delete(0, tk.END)
        self.password_entry.delete(0, tk.END)

# ---------------- HomePage ----------------
class HomePage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        card = tk.Frame(self, bg=CARD_COLOR, bd=1, relief="groove")
        card.place(relx=0.5, rely=0.5, anchor="center", width=600, height=680) # Increased height
        tk.Label(card, text="Welcome to RMX Joss Carbon Tracking System", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,16,"bold")).pack(pady=20)
        self.user_label = tk.Label(card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12))
        self.user_label.pack(pady=10)
        
        # Store button references for role-based access control
        self.btn_data = tk.Button(card, text="Fuel and Energy", command=lambda: controller.show_frame("DataEntryPage"),
                                 bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_data, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_scope3 = tk.Button(card, text="Scope 3", command=lambda: controller.show_frame("Scope3Page"),
                                 bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_scope3, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_emission = tk.Button(card, text="Emission Data", command=lambda: controller.show_frame("EmissionDataPage"),
                                     bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_emission, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_analysis = tk.Button(card, text="Analysis", command=lambda: controller.show_frame("AnalysisPage"),
                                     bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_analysis, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_solar = tk.Button(card, text="Solar", command=lambda: controller.show_frame("SolarEntryPage"),
                                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_solar, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_prod = tk.Button(card, text="Production Data", command=lambda: controller.show_frame("ProductionDataPage"),
                                 bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_prod, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_admin = tk.Button(card, text="Admin Panel", command=lambda: controller.show_frame("AdminPage"),
                                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_admin, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_water_waste = tk.Button(card,text="Water and Waste Water",command=lambda: controller.show_frame("WastewaterPage"),bg=PRIMARY_COLOR,fg="white",font=(FONT_FAMILY, 12, "bold"),width=20)
        add_hover(self.btn_water_waste, PRIMARY_COLOR, PRIMARY_HOVER)
        
        self.btn_waste_mgmt = tk.Button(card, text="Waste Management", command=lambda: controller.show_frame("WasteManagementPage"),bg=PRIMARY_COLOR,fg="white",font=(FONT_FAMILY, 12, "bold"),width=20)
        add_hover(self.btn_waste_mgmt, PRIMARY_COLOR, PRIMARY_HOVER)

        
        self.btn_logout = tk.Button(card, text="Logout", command=lambda: controller.logout(),
                                   bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,12,"bold"), width=20)
        add_hover(self.btn_logout, DANGER_COLOR, DANGER_HOVER)
        
          # or grid as per your layout


    def tkraise(self, above=None):
        self.user_label.config(text=f"Logged in as: {self.controller.email} ({self.controller.user_role})")
        
        # Show/hide buttons based on user role
        role = self.controller.user_role
        
        # Data Entry - All roles can access
        self.btn_data.pack(pady=10)
        
        # Scope 3 - All roles can access
        self.btn_scope3.pack(pady=10)
        
        # Solar Entry - All roles can access  
        self.btn_solar.pack(pady=10)
        
        # Water and Waste Water - Admin and Manager can access
        self.btn_water_waste.pack(pady=10)
        
        # Waste Management - Admin and Manager can access
        self.btn_waste_mgmt.pack(pady=10)
        
        # Emission Data - Manager and Admin can access
        if role in ["Manager", "Admin"]:
            self.btn_emission.pack(pady=10)
        else:
            self.btn_emission.pack_forget()
            
        # Analysis - Manager and Admin can access
        if role in ["Manager", "Admin"]:
            self.btn_analysis.pack(pady=10)
        else:
            self.btn_analysis.pack_forget()
            
        # Production Data - Manager and Admin can access
        if role in ["Manager", "Admin"]:
            self.btn_prod.pack(pady=10)
        else:
            self.btn_prod.pack_forget()
            
            
        # Admin Panel - Only Admin can access
        if role == "Admin":
            self.btn_admin.pack(pady=10)
        else:
            self.btn_admin.pack_forget()
                        
        # Logout - All roles can access
        self.btn_logout.pack(pady=10)
        
        super().tkraise(above)

# ---------------- EmployeeCommutePage ----------------
class EmployeeCommutePage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self._data_loaded = False
        self.commute_data = []
        self._build_ui()

    def _build_ui(self):
        # Main frame for padding and background
        main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        main_frame.pack(fill="both", expand=True)

        # Header
        header_label = tk.Label(main_frame, text="Employee Commute Emissions",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 20, "bold"))
        header_label.pack(pady=10)

        # Header card for user info
        header_card = create_card(main_frame)
        tk.Label(header_card, text="Employee Commute Emissions", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY, 16, "bold")).pack(pady=10)
        self.user_label = tk.Label(header_card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 12))
        self.user_label.pack(pady=5)

        # Filters frame
        filter_frame = tk.Frame(main_frame, bg=BACKGROUND_COLOR)
        filter_frame.pack(pady=10)

        filters = [
            ("Work Unit:", "workunit", ["All"]),
            ("Vehicle:", "vehicle", ["All"]),
            ("Month:", "month", ["All"]),
            ("Year:", "year", ["All"]) 
        ]

        self.filter_vars = {}
        self.filter_boxes = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=14)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            self.filter_boxes[key] = cb
            col += 2

        tk.Button(filter_frame, text="Apply Filters", command=self.apply_filters,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col, padx=10)
        tk.Button(filter_frame, text="Clear Filters", command=self.clear_filters,
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+1, padx=5)
        tk.Button(filter_frame, text="Refresh", command=self._on_refresh,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+2, padx=10)

        # Table card
        table_card = create_card(main_frame)
        cols = ("EMPCODE", "EMPNAME", "ADDRESS", "DISTANCE", "VEHICLE",
                "WORKUNIT", "FUELTYPE", "MONTH", "YEAR",
                "PRESENTDAYS", "FACTOR", "TOTAL_EMISSION", "Emission_Name")
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=20)
        for colname in cols:
            self.tree.heading(colname, text=colname.replace("_", " "))
            self.tree.column(colname, anchor=tk.CENTER, width=110)
        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_card.grid_columnconfigure(0, weight=1)
        table_card.grid_rowconfigure(0, weight=1)

        # Bottom navigation / actions
        btn_frame = tk.Frame(main_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        for txt, cmd in [("Export to Excel", self.export_to_excel),
                         ("Back to Home", lambda: self.controller.show_frame("HomePage"))]:
            color = PRIMARY_COLOR if txt != "Back to Home" else DANGER_COLOR
            btn = tk.Button(btn_frame, text=txt, command=cmd,
                            bg=color, fg="white", font=(FONT_FAMILY,12,"bold"), padx=15, pady=8)
            btn.pack(side="left", padx=5)
            add_hover(btn, color, PRIMARY_HOVER if color == PRIMARY_COLOR else DANGER_HOVER)

    def _process_all_commute_data(self):
        """Process and store commute emissions for all available (month, year) pairs."""
        conn = get_db_connection()
        if not conn:
            reset_connection_pool()
            messagebox.showerror("Database Error", "Database connection is not available.")
            return
        try:
            cursor = conn.cursor()
            # Get all unique (month, year) pairs from COMBINE.dbo.CATTENDANCE
            cursor.execute("SELECT DISTINCT MONTH, YEAR FROM COMBINE.dbo.CATTENDANCE")
            periods = cursor.fetchall()

            for period in periods:
                month, year = period.MONTH, period.YEAR

                # Delete existing records for this period
                cursor.execute("DELETE FROM employees_commute_emission WHERE MONTH = ? AND YEAR = ?", (month, year))

                # Calculate and insert new records by joining tables
                cursor.execute("""
                    SELECT 
                        e.EMPCODE, e.EMPNAME, e.ADDRESS, e.DISTANCE,
                        e.VEHICLE, e.WORKUNIT, e.FUELTYPE,
                        c.PRESENTDAYS,
                        COALESCE(bothMatch.Factor, vehOnly.Factor, fuelOnly.Factor) AS Factor
                    FROM COMBINE.dbo.CEMPLOYEEMASTER e
                    INNER JOIN COMBINE.dbo.CATTENDANCE c 
                        ON e.EMPCODE = c.EMPCODE
                    OUTER APPLY (
                        SELECT TOP 1 m1.Factor
                        FROM RMXCarbonDB.dbo.emission_master_data m1
                        WHERE REPLACE(UPPER(LTRIM(RTRIM(m1.Emission_Category))), ' ', '') COLLATE SQL_Latin1_General_CP1_CI_AS = 'SCOPE3'
                          AND UPPER(LTRIM(RTRIM(m1.Emission_Name))) COLLATE SQL_Latin1_General_CP1_CI_AS = 'EMPLOYEE COMMUTE'
                          AND UPPER(LTRIM(RTRIM(m1.Sub_Emission_Name))) COLLATE SQL_Latin1_General_CP1_CI_AS = UPPER(LTRIM(RTRIM(e.VEHICLE))) COLLATE SQL_Latin1_General_CP1_CI_AS
                          AND UPPER(LTRIM(RTRIM(m1.Emission_Type))) COLLATE SQL_Latin1_General_CP1_CI_AS = UPPER(LTRIM(RTRIM(e.FUELTYPE))) COLLATE SQL_Latin1_General_CP1_CI_AS
                    ) bothMatch
                    OUTER APPLY (
                        SELECT TOP 1 m2.Factor
                        FROM RMXCarbonDB.dbo.emission_master_data m2
                        WHERE REPLACE(UPPER(LTRIM(RTRIM(m2.Emission_Category))), ' ', '') COLLATE SQL_Latin1_General_CP1_CI_AS = 'SCOPE3'
                          AND UPPER(LTRIM(RTRIM(m2.Emission_Name))) COLLATE SQL_Latin1_General_CP1_CI_AS = 'EMPLOYEE COMMUTE'
                          AND UPPER(LTRIM(RTRIM(m2.Sub_Emission_Name))) COLLATE SQL_Latin1_General_CP1_CI_AS = UPPER(LTRIM(RTRIM(e.VEHICLE))) COLLATE SQL_Latin1_General_CP1_CI_AS
                    ) vehOnly
                    OUTER APPLY (
                        SELECT TOP 1 m3.Factor
                        FROM RMXCarbonDB.dbo.emission_master_data m3
                        WHERE REPLACE(UPPER(LTRIM(RTRIM(m3.Emission_Category))), ' ', '') COLLATE SQL_Latin1_General_CP1_CI_AS = 'SCOPE3'
                          AND UPPER(LTRIM(RTRIM(m3.Emission_Name))) COLLATE SQL_Latin1_General_CP1_CI_AS = 'EMPLOYEE COMMUTE'
                          AND UPPER(LTRIM(RTRIM(m3.Emission_Type))) COLLATE SQL_Latin1_General_CP1_CI_AS = UPPER(LTRIM(RTRIM(e.FUELTYPE))) COLLATE SQL_Latin1_General_CP1_CI_AS
                    ) fuelOnly
                    WHERE c.MONTH = ? AND c.YEAR = ?
                """, (month, year))
                rows = cursor.fetchall()

                for row in rows:
                    emp_code = row.EMPCODE if hasattr(row, 'EMPCODE') else row[0]
                    emp_name = row.EMPNAME if hasattr(row, 'EMPNAME') else row[1]
                    address = row.ADDRESS if hasattr(row, 'ADDRESS') else row[2]
                    distance_val = row.DISTANCE if hasattr(row, 'DISTANCE') else row[3]
                    vehicle_val = row.VEHICLE if hasattr(row, 'VEHICLE') else row[4]
                    workunit = row.WORKUNIT if hasattr(row, 'WORKUNIT') else row[5]
                    # Map special case: when WORKUNIT is 'GNOID' treat as '2B-4'
                    if isinstance(workunit, str) and workunit.strip().upper() == 'GNOID':
                        workunit = '2B-4'
                    fueltype = row.FUELTYPE if hasattr(row, 'FUELTYPE') else row[6]
                    presentdays_val = row.PRESENTDAYS if hasattr(row, 'PRESENTDAYS') else row[7]
                    factor_val = row.Factor if hasattr(row, 'Factor') else row[8]
                    # Unit removed; ensure index alignment for fetched columns

                    factor = factor_val if factor_val is not None else 0.0
                    distance = distance_val if distance_val is not None else 0.0
                    presentdays = presentdays_val if presentdays_val is not None else 0


                    total_emission = Decimal(str(presentdays)) * (2 * Decimal(str(distance)) * Decimal(str(factor)))
                    total_emission = total_emission.quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP)

                    cursor.execute("""
                        INSERT INTO employees_commute_emission (
                            EMPCODE, EMPNAME, ADDRESS, DISTANCE, VEHICLE, 
                            WORKUNIT, FUELTYPE, MONTH, YEAR, 
                            PRESENTDAYS, FACTOR, TOTAL_EMISSION, Emission_Name
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        emp_code, emp_name, address, 
                        distance, vehicle_val, workunit, fueltype,
                        month, year, presentdays, factor, total_emission, 'Employee Commute'
                    ))
            conn.commit()
        except pyodbc.Error as e:
            reset_connection_pool()
            messagebox.showerror("Database Error", f"Failed to process commute data:\n{e}")

    def _on_refresh(self):
        try:
            self.controller.config(cursor="wait")
            self.update()
            self._process_all_commute_data()
            self._load_emission_data()
            self._data_loaded = True
            messagebox.showinfo("Refresh", "Data refreshed successfully!")
        finally:
            self.controller.config(cursor="")

    def _load_emission_data(self):
        """Load emission data into local list and display."""
        conn = get_db_connection()
        if not conn:
            reset_connection_pool()
            return
        try:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT EMPCODE, EMPNAME, ADDRESS, DISTANCE, VEHICLE,
                       WORKUNIT, FUELTYPE, MONTH, YEAR,
                       PRESENTDAYS, FACTOR, TOTAL_EMISSION, Emission_Name
                FROM employees_commute_emission
                ORDER BY YEAR DESC, MONTH DESC, EMPCODE
            """
            )
            rows = cursor.fetchall()
            self.commute_data = [list(row) for row in rows]
            self.filtered_data = self.commute_data[:]
            self._update_filter_options()
            self._display_data(self.filtered_data)
        except pyodbc.Error as e:
            reset_connection_pool()
            messagebox.showerror("Database Error", f"Failed to load emission data:\n{e}")

    def _update_filter_options(self):
        if not hasattr(self, 'commute_data') or not self.commute_data:
            return
        workunits = sorted(set(rec[5] for rec in self.commute_data if rec[5]))
        vehicles = sorted(set(rec[4] for rec in self.commute_data if rec[4]))
        months = sorted(set(rec[7] for rec in self.commute_data if rec[7]))
        years = sorted(set(str(rec[8]) for rec in self.commute_data if rec[8] is not None))
        self.filter_boxes["workunit"]["values"] = ["All"] + workunits
        self.filter_boxes["vehicle"]["values"] = ["All"] + vehicles
        self.filter_boxes["month"]["values"] = ["All"] + months
        self.filter_boxes["year"]["values"] = ["All"] + years
        for key in self.filter_boxes:
            self.filter_vars[key].set("All")

    def apply_filters(self):
        if not hasattr(self, 'commute_data') or not self.commute_data:
            return
        flts = self.filter_vars
        filtered = []
        for rec in self.commute_data:
            if ((flts["workunit"].get() == "All" or rec[5] == flts["workunit"].get()) and
                (flts["vehicle"].get() == "All" or rec[4] == flts["vehicle"].get()) and
                (flts["month"].get() == "All" or rec[7] == flts["month"].get()) and
                (flts["year"].get() == "All" or str(rec[8]) == flts["year"].get())):
                filtered.append(rec)
        self.filtered_data = filtered
        self._display_data(self.filtered_data)

    def clear_filters(self):
        for var in self.filter_vars.values():
            var.set("All")
        self.filtered_data = self.commute_data[:]
        self._display_data(self.filtered_data)

    def _display_data(self, data):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for values in data:
            row = list(values)
            for i in [3, 10, 11]:
                if isinstance(row[i], Decimal):
                    row[i] = str(row[i].quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
                elif row[i] is None:
                    row[i] = '0.00'
                else:
                    row[i] = str(row[i])
            # Ensure Emission_Name is present and set if missing
            if len(row) < 14:
                row.append('Employee Commute')
            elif not row[13]:
                row[13] = 'Employee Commute'
            for i in range(len(row)):
                if row[i] is None:
                    row[i] = 'N/A'
                if isinstance(row[i], str):
                    row[i] = row[i].strip()
            self.tree.insert("", tk.END, values=row)

    def export_to_excel(self):
        if not hasattr(self, 'filtered_data') or not self.filtered_data:
            messagebox.showwarning("No Data", "No data to export.")
            return
        try:
            df = pd.DataFrame(self.filtered_data, columns=[
                "EMPCODE", "EMPNAME", "ADDRESS", "DISTANCE", "VEHICLE",
                "UNIT", "WORKUNIT", "FUELTYPE", "MONTH", "YEAR",
                "PRESENTDAYS", "FACTOR", "TOTAL_EMISSION", "Emission_Name"
            ])
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fn = f"employee_commute_{ts}.xlsx"
            df.to_excel(fn, index=False, engine='openpyxl')
            messagebox.showinfo("Export Successful", f"Data exported to {fn}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export data: {str(e)}")

# ---------------- PurchaseGoodsAndServicesPage ----------------
class PurchaseGoodsAndServicesPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self._data_loaded = False
        self.purchase_data = []  # Store purchase data for filtering
        self._build_ui()

    def _build_ui(self):
        self.main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        header_label = tk.Label(self.main_frame, text="RMX Joss Carbon Emission Tracking System",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 20, "bold"))
        header_label.pack(pady=10)

        header_card = create_card(self.main_frame)
        tk.Label(header_card, text="Purchase Goods & Services Emissions", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY, 16, "bold")).pack(pady=10)
        self.user_label = tk.Label(header_card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 12))
        self.user_label.pack(pady=5)

        filter_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        filter_frame.pack(pady=10)
        
        filters = [
            ("Company Unit:", "company_unit", ["All"]),
            ("Month:", "month", ["All"]),
            ("Year:", "year", ["All"]),
            ("Sub Emission Name:", "sub_emission_name", ["All"]),
            ("Emission Type:", "emission_type", ["All"])
        ]
        
        self.filter_vars = {}
        self.filter_boxes = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=12)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            self.filter_boxes[key] = cb
            col += 2

        tk.Button(filter_frame, text="Apply Filters", command=self.apply_filters,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col, padx=10)
        tk.Button(filter_frame, text="Clear Filters", command=self.clear_filters,
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+1, padx=5)
        tk.Button(filter_frame, text="Refresh from Source", command=self._on_refresh,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+2, padx=10)

        table_card = create_card(self.main_frame)
        cols = ("Company Unit", "Month", "Year", "Item Name", "Emission Name", "Sub Emission Name", 
                "Emission Type", "Unit", "QTY", "Factor", "Total")
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=20)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=100)
        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_card.grid_columnconfigure(0, weight=1)
        table_card.grid_rowconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.on_treeview_double_click)

        btn_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        for txt, cmd in [("Refresh", self._on_refresh),
                         ("Export to Excel", self.export_to_excel),
                         ("Go to Data Entry", lambda: self.controller.show_frame("DataEntryPage")),
                         ("Go to Analysis", lambda: self.controller.show_frame("AnalysisPage")),
                         ("Back to Home", lambda: self.controller.show_frame("HomePage"))]:
            bgc = PRIMARY_COLOR if txt != "Back to Home" else DANGER_COLOR
            btn = tk.Button(btn_frame, text=txt, command=cmd, bg=bgc, fg="white",
                            font=(FONT_FAMILY, 12, "bold"), padx=15, pady=8)
            btn.pack(side="left", padx=5)
            add_hover(btn, bgc, PRIMARY_HOVER if bgc == PRIMARY_COLOR else DANGER_HOVER)

    def _process_purchase_data(self):
        """Process and store purchase goods and services emissions using ETL logic."""
        conn = get_db_connection()
        if not conn:
            reset_connection_pool()
            messagebox.showerror("Database Error", "Database connection is not available.")
            return
        try:
            cursor = conn.cursor()
            
            # Clear existing data
            cursor.execute("DELETE FROM purchase_good_and_service")
            
            # ETL: Join Purchase_Good_and_Services view with emission_master_data
            # Using the three matching rules:
            # 1. Standard Item Group = Sub_Emission_Name
            # 2. Material Category = Emission_Type  
            # 3. Standard UOM = Unit
            
            # First, let's check if the view exists and get its structure
            cursor.execute("""
                SELECT COUNT(*) FROM INFORMATION_SCHEMA.VIEWS 
                WHERE TABLE_NAME = 'Purchase_Good_and_Services'
            """)
            view_exists = cursor.fetchone()[0]
            
            if view_exists == 0:
                messagebox.showerror("Error", 
                    "The view 'dbo.Purchase_Good_and_Services' does not exist.\n\n"
                    "Please create the view with the following columns:\n"
                    "DEPARTMENT, Address, Address2, company_unit, Branch, Unit,\n"
                    "Item Description, ItemName, Item Group, Standard Item Group,\n"
                    "Material Category, QTY, UOM, Standard UOM, Month, Year")
                return
            
            # Check if emission_master_data table exists
            cursor.execute("""
                SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES 
                WHERE TABLE_NAME = 'emission_master_data'
            """)
            master_exists = cursor.fetchone()[0]
            
            if master_exists == 0:
                messagebox.showerror("Error", "The table 'emission_master_data' does not exist. Please create it first.")
                return
            
            # Perform the ETL process
            cursor.execute("""
                SELECT 
                    p.company_unit,
                    p.Month,
                    p.Year,
                    p.ItemName,
                    p.[Standard Item Group],
                    p.[Material Category],
                    p.[Standard UOM],
                    p.QTY,
                    e.Sub_Emission_Name,
                    e.Emission_Type,
                    e.Unit,
                    e.Factor
                FROM dbo.Purchase_Good_and_Services p
                LEFT JOIN emission_master_data e ON 
                    p.[Standard Item Group] COLLATE SQL_Latin1_General_CP1_CI_AS = e.Sub_Emission_Name COLLATE SQL_Latin1_General_CP1_CI_AS AND
                    p.[Material Category] COLLATE SQL_Latin1_General_CP1_CI_AS = e.Emission_Type COLLATE SQL_Latin1_General_CP1_CI_AS AND
                    p.[Standard UOM] COLLATE SQL_Latin1_General_CP1_CI_AS = e.Unit COLLATE SQL_Latin1_General_CP1_CI_AS
                --WHERE p.QTY IS NOT NULL AND p.QTY > 0
                ORDER BY p.company_unit, p.Month, p.Year, p.ItemName
            """)
            rows = cursor.fetchall()

            if not rows:
                logging.info("No data found in Purchase_Good_and_Services view")
                return

            processed_count = 0
            for row in rows:
                try:
                    company_unit = row.company_unit if hasattr(row, 'company_unit') else row[0]
                    month = row.Month if hasattr(row, 'Month') else row[1]
                    year = row.Year if hasattr(row, 'Year') else row[2]
                    item_name = row.ItemName if hasattr(row, 'ItemName') else row[3]
                    standard_item_group = row.Standard_Item_Group if hasattr(row, 'Standard_Item_Group') else row[4]
                    material_category = row.Material_Category if hasattr(row, 'Material_Category') else row[5]
                    standard_uom = row.Standard_UOM if hasattr(row, 'Standard_UOM') else row[6]
                    qty = row.QTY if hasattr(row, 'QTY') else row[7]
                    sub_emission_name = row.Sub_Emission_Name if hasattr(row, 'Sub_Emission_Name') else row[8]
                    emission_type = row.Emission_Type if hasattr(row, 'Emission_Type') else row[9]
                    unit = row.Unit if hasattr(row, 'Unit') else row[10]
                    factor = row.Factor if hasattr(row, 'Factor') else row[11]

                    # Handle NULL values
                    company_unit = company_unit if company_unit is not None else 'Unknown'
                    month = month if month is not None else 'Unknown'
                    year = year if year is not None else 'Unknown'
                    item_name = item_name if item_name is not None else 'Unknown'
                    sub_emission_name = sub_emission_name if sub_emission_name is not None else 'Unknown'
                    emission_type = emission_type if emission_type is not None else 'Unknown'
                    unit = unit if unit is not None else (standard_uom if standard_uom is not None else 'Unknown')
                    qty = qty if qty is not None else 0
                    factor = factor if factor is not None else 0

                    # Calculate total
                    total = Decimal(str(qty)) * Decimal(str(factor))
                    total = total.quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP)

                    cursor.execute("""
                        INSERT INTO purchase_good_and_service (
                            company_unit, Month, Year, ItemName, Emission_Name, Sub_Emission_Name, 
                            Emission_Type, Unit, QTY, Factor, total
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        company_unit, month, year, item_name, 'Purchase Goods and Services', sub_emission_name,
                        emission_type, unit, qty, factor, total
                    ))
                    processed_count += 1
                    
                    # Update progress every 100 records
                    if processed_count % 100 == 0:
                        logging.info(f"Processed {processed_count} records...")
                        
                except Exception as e:
                    logging.error(f"Error processing row {processed_count}: {str(e)}")
                    continue
            
            conn.commit()
            logging.info("Purchase goods and services data processed successfully")
            
        except pyodbc.Error as e:
            reset_connection_pool()
            error_msg = str(e)
            logging.error(f"Database error processing purchase data: {error_msg}")
            if "computed column" in error_msg.lower():
                messagebox.showerror("Database Error", 
                    "The 'total' column appears to be a computed column. Please drop and recreate the purchase_good_and_service table.")
            elif "invalid column name" in error_msg.lower():
                messagebox.showerror("Database Error", 
                    "Column name mismatch. Please check the Purchase_Good_and_Services view structure.")
            else:
                messagebox.showerror("Database Error", f"Failed to process purchase data:\n{error_msg}")
        except Exception as e:
            logging.error(f"Error processing purchase data: {str(e)}")
            messagebox.showerror("Error", f"Failed to process purchase data:\n{e}")

    def apply_filters(self):
        """Apply filters to the purchase data."""
        if not self.purchase_data:
            return
            
        flts = self.filter_vars
        filtered = []
        
        for record in self.purchase_data:
            # Check each filter condition
            if ((flts["company_unit"].get() == "All" or record[0] == flts["company_unit"].get()) and
                (flts["month"].get() == "All" or record[1] == flts["month"].get()) and
                (flts["year"].get() == "All" or record[2] == flts["year"].get()) and
                #(flts["item_name"].get() == "All" or record[3] == flts["item_name"].get()) and  # Removed
                (flts["sub_emission_name"].get() == "All" or record[5] == flts["sub_emission_name"].get()) and
                (flts["emission_type"].get() == "All" or record[6] == flts["emission_type"].get())):
                filtered.append(record)
        
        self._display_data(filtered)

    def clear_filters(self):
        """Clear all filters and show all data."""
        for var in self.filter_vars.values():
            var.set("All")
        self._display_data(self.purchase_data)

    def _update_filter_options(self):
        if not self.purchase_data:
            return
        company_units = sorted(set(record[0] for record in self.purchase_data if record[0]))
        months = sorted(set(record[1] for record in self.purchase_data if record[1]))
        years = sorted(set(record[2] for record in self.purchase_data if record[2]))
        sub_emission_names = sorted(set(record[5] for record in self.purchase_data if record[5]))
        emission_types = sorted(set(record[6] for record in self.purchase_data if record[6]))
        self.filter_boxes["company_unit"]["values"] = ["All"] + company_units
        self.filter_boxes["month"]["values"] = ["All"] + months
        self.filter_boxes["year"]["values"] = ["All"] + years
        self.filter_boxes["sub_emission_name"]["values"] = ["All"] + sub_emission_names
        self.filter_boxes["emission_type"]["values"] = ["All"] + emission_types
        # Optionally reset to 'All' after update
        for key in self.filter_boxes:
            self.filter_vars[key].set("All")

    def _display_data(self, data):
        """Display the given data in the treeview."""
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        # Add filtered data
        for record in data:
            values = list(record)
            # Format numeric values
            for i in [8, 9, 10]:  # QTY, Factor, total columns
                if isinstance(values[i], Decimal):
                    values[i] = str(values[i].quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
                elif values[i] is None:
                    values[i] = '0.00'
                else:
                    values[i] = str(values[i])
            # Clean up string values
            for i in range(len(values)):
                if values[i] is None:
                    values[i] = 'N/A'
                if isinstance(values[i], str):
                    values[i] = values[i].strip()
            self.tree.insert("", tk.END, values=values)

    def _on_refresh(self):
        try:
            # Show processing message
            self.controller.config(cursor="wait")
            self.update()
            
            self._process_purchase_data()
            self._load_purchase_data()
            self._data_loaded = True
            messagebox.showinfo("Refresh", "Data refreshed successfully!")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to refresh data: {str(e)}")
        finally:
            self.controller.config(cursor="")
    
    def _load_data_if_needed(self):
        """Load data only if not already loaded."""
        if not self._data_loaded:
            self._process_purchase_data()
            self._load_purchase_data()
            self._data_loaded = True
    


    def _load_purchase_data(self):
        """Load purchase data into Treeview."""
        conn = get_db_connection()
        if not conn:
            reset_connection_pool()
            return
        try:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT company_unit, Month, Year, ItemName, Emission_Name, Sub_Emission_Name,
                       Emission_Type, Unit, QTY, Factor, total
                FROM purchase_good_and_service
                ORDER BY Year DESC, Month DESC, company_unit, ItemName
            """)
            rows = cursor.fetchall()
            self.purchase_data = [list(row) for row in rows]
            self.filtered_data = self.purchase_data[:]
            self._update_filter_options()
            self._display_data(self.filtered_data)
        except pyodbc.Error as e:
            reset_connection_pool()
            messagebox.showerror("Database Error", f"Failed to load purchase data:\n{e}")

    def on_treeview_double_click(self, event):
        """Handle double-click on table row."""
        item = self.tree.selection()
        if item:
            values = self.tree.item(item, "values")
            # Show details in a message box
            details = f"""Purchase Goods & Services Details:
            
Company Unit: {values[0]}
Month: {values[1]}
Year: {values[2]}
Item Name: {values[3]}
Emission Name: {values[4]}
Sub Emission Name: {values[5]}
Emission Type: {values[6]}
Unit: {values[7]}
QTY: {values[8]}
Factor: {values[9]}
Total: {values[10]}"""
            messagebox.showinfo("Record Details", details)

    def export_to_excel(self):
        """Export filtered data to Excel."""
        if not hasattr(self, 'filtered_data') or not self.filtered_data:
            messagebox.showwarning("No Data", "No data to export.")
            return
        try:
            import pandas as pd
            from datetime import datetime
            df = pd.DataFrame(self.filtered_data, columns=[
                "Company Unit", "Month", "Year", "Item Name", "Emission Name", 
                "Sub Emission Name", "Emission Type", "Unit", "QTY", "Factor", "Total"
            ])
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"purchase_goods_services_{timestamp}.xlsx"
            df.to_excel(filename, index=False, engine='openpyxl')
            messagebox.showinfo("Export Successful", f"Data exported to {filename}")
        except ImportError:
            messagebox.showerror("Export Error", "pandas and openpyxl are required for Excel export.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export data: {str(e)}")

# ---------------- ProductionDataPage ----------------
class ProductionDataPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self._data_loaded = False
        self.production_data = []
        self._build_ui()

    def _build_ui(self):
        self.main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        header_label = tk.Label(self.main_frame, text="RMX Joss Carbon Emission Tracking System",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 20, "bold"))
        header_label.pack(pady=10)

        header_card = create_card(self.main_frame)
        tk.Label(header_card, text="Production Data", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY, 16, "bold")).pack(pady=10)
        self.user_label = tk.Label(header_card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 12))
        self.user_label.pack(pady=5)

        filter_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        filter_frame.pack(pady=10)

        filters = [
            ("Company Unit:", "company_unit", ["All"]),
            ("Month:", "month", ["All"]),
            ("Year:", "year", ["All"]),
            ("Data Source:", "data_source", ["All"]),
            ("UOM:", "uom", ["All"]) 
        ]

        self.filter_vars = {}
        self.filter_boxes = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY, 10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=14)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            self.filter_boxes[key] = cb
            col += 2

        tk.Button(filter_frame, text="Apply Filters", command=self.apply_filters,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col, padx=10)
        tk.Button(filter_frame, text="Clear Filters", command=self.clear_filters,
                  bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+1, padx=5)
        tk.Button(filter_frame, text="Refresh", command=self._on_refresh,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY, 10, "bold"), padx=10, pady=5).grid(row=0, column=col+2, padx=10)

        table_card = create_card(self.main_frame)
        cols = ("Data Source", "Item", "Company Unit", "QTY", "Month", "Year", "UOM")
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=20)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=120)
        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_card.grid_columnconfigure(0, weight=1)
        table_card.grid_rowconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.on_treeview_double_click)

        btn_frame = tk.Frame(self.main_frame, bg=BACKGROUND_COLOR)
        btn_frame.pack(pady=20)
        for txt, cmd in [("Refresh", self._on_refresh),
                         ("Export to Excel", self.export_to_excel),
                         ("Back to Home", lambda: self.controller.show_frame("HomePage"))]:
            bgc = PRIMARY_COLOR if txt != "Back to Home" else DANGER_COLOR
            btn = tk.Button(btn_frame, text=txt, command=cmd, bg=bgc, fg="white",
                            font=(FONT_FAMILY, 12, "bold"), padx=15, pady=8)
            btn.pack(side="left", padx=5)
            add_hover(btn, bgc, PRIMARY_HOVER if bgc == PRIMARY_COLOR else DANGER_HOVER)

    def _on_refresh(self):
        try:
            self.controller.config(cursor="wait")
            self.update()
            self._load_production_data()
            self._data_loaded = True
            messagebox.showinfo("Refresh", "Data refreshed successfully!")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to refresh data: {str(e)}")
        finally:
            self.controller.config(cursor="")

    def _load_data_if_needed(self):
        if not self._data_loaded:
            self._load_production_data()
            self._data_loaded = True

    def _load_production_data(self):
        conn = get_db_connection()
        if not conn:
            reset_connection_pool()
            return
        try:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT [Data_Source], [Item], [company_unit], [qty], [Month], [Year], [UOM]
                FROM [RMXCarbonDB].[dbo].[production_data_view]
                ORDER BY [Year] DESC, [Month] DESC, [company_unit], [Item]
            """)
            rows = cursor.fetchall()
            self.production_data = [list(row) for row in rows]
            self.filtered_data = self.production_data[:]
            self._update_filter_options()
            self._display_data(self.filtered_data)
        except pyodbc.Error as e:
            reset_connection_pool()
            messagebox.showerror("Database Error", f"Failed to load production data:\n{e}")

    def _update_filter_options(self):
        if not self.production_data:
            return
        company_units = sorted(set(rec[2] for rec in self.production_data if rec[2]))
        months = sorted(set(rec[4] for rec in self.production_data if rec[4]))
        years = sorted(set(rec[5] for rec in self.production_data if rec[5]))
        data_sources = sorted(set(rec[0] for rec in self.production_data if rec[0]))
        uoms = sorted(set(rec[6] for rec in self.production_data if rec[6]))
        self.filter_boxes["company_unit"]["values"] = ["All"] + company_units
        self.filter_boxes["month"]["values"] = ["All"] + months
        self.filter_boxes["year"]["values"] = ["All"] + [str(y) for y in years]
        self.filter_boxes["data_source"]["values"] = ["All"] + data_sources
        self.filter_boxes["uom"]["values"] = ["All"] + uoms
        for key in self.filter_boxes:
            self.filter_vars[key].set("All")

    def apply_filters(self):
        if not self.production_data:
            return
        flts = self.filter_vars
        filtered = []
        for rec in self.production_data:
            if ((flts["company_unit"].get() == "All" or rec[2] == flts["company_unit"].get()) and
                (flts["month"].get() == "All" or rec[4] == flts["month"].get()) and
                (flts["year"].get() == "All" or str(rec[5]) == flts["year"].get()) and
                (flts["data_source"].get() == "All" or rec[0] == flts["data_source"].get()) and
                (flts["uom"].get() == "All" or rec[6] == flts["uom"].get())):
                filtered.append(rec)
        self._display_data(filtered)

    def clear_filters(self):
        for var in self.filter_vars.values():
            var.set("All")
        self._display_data(self.production_data)

    def _display_data(self, data):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for rec in data:
            values = list(rec)
            # qty is index 3
            if isinstance(values[3], Decimal):
                values[3] = str(values[3].quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
            else:
                values[3] = str(values[3]) if values[3] is not None else '0.00'
            # string clean
            for i in range(len(values)):
                if values[i] is None:
                    values[i] = 'N/A'
                if isinstance(values[i], str):
                    values[i] = values[i].strip()
            self.tree.insert("", tk.END, values=values)

    def on_treeview_double_click(self, event):
        item = self.tree.selection()
        if item:
            values = self.tree.item(item, "values")
            details = f"""Production Data Details:
            
Data Source: {values[0]}
Item: {values[1]}
Company Unit: {values[2]}
QTY: {values[3]}
Month: {values[4]}
Year: {values[5]}
UOM: {values[6]}"""
            messagebox.showinfo("Record Details", details)

    def export_to_excel(self):
        if not hasattr(self, 'filtered_data') or not self.filtered_data:
            messagebox.showwarning("No Data", "No data to export.")
            return
        try:
            import pandas as pd
            from datetime import datetime
            df = pd.DataFrame(self.filtered_data, columns=[
                "Data Source", "Item", "Company Unit", "QTY", "Month", "Year", "UOM"
            ])
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"production_data_{timestamp}.xlsx"
            df.to_excel(filename, index=False, engine='openpyxl')
            messagebox.showinfo("Export Successful", f"Data exported to {filename}")
        except ImportError:
            messagebox.showerror("Export Error", "pandas and openpyxl are required for Excel export.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export data: {str(e)}")

# ---------------- SolarEntryPage ----------------
class SolarEntryPage(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=BACKGROUND_COLOR)
        self.controller = controller
        self.sort_ascending = True
        self.main_frame = tk.Frame(self, bg=BACKGROUND_COLOR)
        self.main_frame.pack(fill="both", expand=True)

        # Import tkcalendar at the top of the file
        from tkcalendar import DateEntry

        header_label = tk.Label(self.main_frame, text="RMX Joss Carbon Emission Tracking System",
                                bg=BACKGROUND_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,20,"bold"))
        header_label.pack(pady=10)

        header_card = create_card(self.main_frame)
        tk.Label(header_card, text="Solar Energy Data Records", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,16,"bold")).pack(pady=10)
        self.user_label = tk.Label(header_card, text="", bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,12))
        self.user_label.pack(pady=5)

        # Create notebook for tabs
        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)

        # Tab 1: Data Entry
        self.entry_tab = ScrollableFrame(self.notebook)
        self.notebook.add(self.entry_tab, text="Solar Data Entry")

        # Tab 2: View Records
        self.view_tab = tk.Frame(self.notebook, bg=BACKGROUND_COLOR)
        self.notebook.add(self.view_tab, text="View Solar Records")

        # Build tabs
        self.build_entry_tab()
        self.build_view_tab()

    def build_entry_tab(self):
        # Top card with unit selection and date
        top_card = create_card(self.entry_tab.scrollable_frame)
        top_card.pack(fill="x", padx=10, pady=5)

        # Company Unit selection
        tk.Label(top_card, text="Choose Company Unit:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=0,padx=10,pady=10,sticky="w")
        self.unit_var = tk.StringVar()
        unit_dd = ttk.Combobox(top_card, textvariable=self.unit_var, state="readonly", width=12,
                               values=["2B-4", "B-37","C-49"])
        unit_dd.grid(row=0,column=1,padx=10,pady=10)
        unit_dd.current(0)

        # Month selection
        tk.Label(top_card, text="Month:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=2,padx=10,pady=10,sticky="w")
        self.month_var = tk.StringVar()
        mon_dd = ttk.Combobox(top_card, textvariable=self.month_var, state="readonly", width=12,
                              values=["January","February","March","April","May","June",
                                     "July","August","September","October","November","December"])
        mon_dd.grid(row=0,column=3,padx=10,pady=10)
        mon_dd.current(0)

        # Year selection
        tk.Label(top_card, text="Year:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=4,padx=10,pady=10,sticky="w")
        cur_year = datetime.now().year
        self.year_var = tk.StringVar(value=str(cur_year))
        yr_dd = ttk.Combobox(top_card, textvariable=self.year_var, state="readonly", width=10,
                             values=[str(y) for y in range(2020,2032)])
        yr_dd.grid(row=0,column=5,padx=10,pady=10)

        # Current date
        tk.Label(top_card, text="Current Date:", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,10,"bold")).grid(row=0,column=6,padx=10,pady=10,sticky="w")
        self.current_date_label = tk.Label(top_card, text=datetime.now().strftime("%Y-%m-%d"),
                                           width=12, bg=CARD_COLOR, fg=TEXT_COLOR, font=(FONT_FAMILY,10))
        self.current_date_label.grid(row=0,column=7,padx=10,pady=10)

        # Data entry card
        entry_card = create_card(self.entry_tab.scrollable_frame)
        entry_card.pack(fill="both", expand=True, padx=10, pady=5)
        
        tk.Label(entry_card, text="Solar Energy Data Entry", bg=CARD_COLOR, fg=TEXT_COLOR,
                 font=(FONT_FAMILY,14,"bold")).pack(pady=10)

        # Form frame
        form_frame = tk.Frame(entry_card, bg=CARD_COLOR)
        form_frame.pack(padx=10, pady=10, fill="x")

        # Headers
        headers = ["Date", "Inverter 1", "Inverter 2", "Inverter 3", "Inverter 4", 
                  "Old total", "New Solar Inverter", "Total Generated", "Unit", "Remark", "Document"]
        for i, header in enumerate(headers):
            tk.Label(form_frame, text=header, bg=CARD_COLOR, fg=TEXT_COLOR, 
                     font=(FONT_FAMILY,10,"bold")).grid(row=0, column=i, padx=5, pady=5)

        # Entry fields
        self.date_var = tk.StringVar()
        self.inverter_vars = [tk.StringVar() for _ in range(4)]
        self.old_total_var = tk.StringVar()
        self.new_solar_var = tk.StringVar()
        self.total_generated_var = tk.StringVar()
        self.unit_var_solar = tk.StringVar(value="Kwh")
        self.remark_var = tk.StringVar()
        self.document_var = tk.StringVar()
        
        # Calendar widget for date entry
        from tkcalendar import DateEntry
        date_picker = DateEntry(form_frame, width=12, background=PRIMARY_COLOR,
                              foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd',
                              textvariable=self.date_var)
        date_picker.grid(row=1, column=0, padx=5, pady=5)

        # Inverter entries
        for i in range(4):
            entry = NumericEntry(form_frame, textvariable=self.inverter_vars[i], width=12)
            entry.grid(row=1, column=i+1, padx=5, pady=5)
            entry.bind('<KeyRelease>', self.update_totals)
            add_focus_effect(entry)

        # Old total (read-only)
        old_total_entry = ttk.Entry(form_frame, textvariable=self.old_total_var, 
                                   width=12, state='readonly')
        old_total_entry.grid(row=1, column=5, padx=5, pady=5)

        # New solar inverter entry
        new_solar_entry = NumericEntry(form_frame, textvariable=self.new_solar_var, width=12)
        new_solar_entry.grid(row=1, column=6, padx=5, pady=5)
        new_solar_entry.bind('<KeyRelease>', self.update_totals)
        add_focus_effect(new_solar_entry)

        # Total generated (read-only)
        total_generated_entry = ttk.Entry(form_frame, textvariable=self.total_generated_var, 
                                        width=12, state='readonly')
        total_generated_entry.grid(row=1, column=7, padx=5, pady=5)

        # Unit dropdown (Kwh)
        unit_dd = ttk.Combobox(form_frame, textvariable=self.unit_var_solar, values=["Kwh"], 
                              state="readonly", width=10)
        unit_dd.grid(row=1, column=8, padx=5, pady=5)
        unit_dd.current(0)

        # Remark entry
        ttk.Entry(form_frame, textvariable=self.remark_var, width=15).grid(row=1, column=9, padx=5, pady=5)

        # Document upload button
        upload_btn = ttk.Button(form_frame, text="Upload", command=self.upload_document)
        upload_btn.grid(row=1, column=10, padx=5, pady=5)

        # Action buttons frame
        btn_frame = tk.Frame(entry_card, bg=CARD_COLOR)
        btn_frame.pack(pady=20)

        # Submit button
        submit_btn = ttk.Button(btn_frame, text="Submit", command=self.submit_data)
        submit_btn.pack(side="left", padx=10)

        # Clear button
        clear_btn = ttk.Button(btn_frame, text="Clear", command=self.clear_form)
        clear_btn.pack(side="left", padx=10)

        # Home button
        home_btn = ttk.Button(btn_frame, text="Home", command=lambda: self.controller.show_frame("HomePage"))
        home_btn.pack(side="left", padx=10)

    def build_view_tab(self):
        # Filters frame
        filter_frame = tk.Frame(self.view_tab, bg=BACKGROUND_COLOR)
        filter_frame.pack(fill="x", padx=10, pady=5)

        # Filter dropdowns
        filters = [
            ("Company Unit:", "unit", ["All", "2B-4", "B-37","C-49"]),
            ("Month:", "month", ["All", "January", "February", "March", "April", "May", "June",
                               "July", "August", "September", "October", "November", "December"]),
            ("Year:", "year", ["All"] + [str(y) for y in range(2020, 2031)])
        ]
        
        self.filter_vars = {}
        col = 0
        for lbl, key, opts in filters:
            tk.Label(filter_frame, text=lbl, bg=BACKGROUND_COLOR, fg=TEXT_COLOR,
                     font=(FONT_FAMILY,10)).grid(row=0, column=col, padx=3, pady=3, sticky="e")
            var = tk.StringVar(value="All")
            self.filter_vars[key] = var
            cb = ttk.Combobox(filter_frame, textvariable=var, values=opts, state="readonly", width=10)
            cb.grid(row=0, column=col+1, padx=3, pady=3)
            col += 2

        # Action buttons
        btn_frame = tk.Frame(filter_frame, bg=BACKGROUND_COLOR)
        btn_frame.grid(row=0, column=col, columnspan=3, padx=5)

        self.btn_edit = tk.Button(btn_frame, text="Edit Selected", command=self.edit_record,
                                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                                  padx=10, pady=5)
        self.btn_edit.pack(side="left", padx=5)
        add_hover(self.btn_edit, PRIMARY_COLOR, PRIMARY_HOVER)

        self.btn_delete = tk.Button(btn_frame, text="Delete Selected", command=self.delete_record,
                                    bg=DANGER_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                                    padx=10, pady=5)
        self.btn_delete.pack(side="left", padx=5)
        add_hover(self.btn_delete, DANGER_COLOR, DANGER_HOVER)

        apply_btn = tk.Button(btn_frame, text="Apply Filters", command=self.apply_filters,
                              bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10,"bold"),
                              padx=10, pady=5)
        apply_btn.pack(side="left", padx=5)
        add_hover(apply_btn, PRIMARY_COLOR, PRIMARY_HOVER)

        # Table frame with proper weights and scrollbars
        table_frame = tk.Frame(self.view_tab, bg=BACKGROUND_COLOR)
        table_frame.pack(fill="both", expand=True, padx=10, pady=5)
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        # Table card
        table_card = create_card(table_frame)
        table_card.pack(fill="both", expand=True)

        cols = ("Gmail", "Entry Date", "Month", "Year", "Company Unit", "Date", "Inverter 1", "Inverter 2",
                "Inverter 3", "Inverter 4", "Old total", "New Solar Inverter", "Total Generated",
                "Unit", "Remark", "Document")

        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=20)

        # Configure optimized column widths
        column_widths = [120, 100, 80, 60, 100, 100, 80, 80, 80, 80, 80, 120, 120, 60, 150, 150]
        for i, (col, width) in enumerate(zip(cols, column_widths)):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, minwidth=60)

        # Scrollbars
        v_scrollbar = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        h_scrollbar = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        # Grid layout
        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scrollbar.grid(row=0, column=1, sticky="ns")
        h_scrollbar.grid(row=1, column=0, sticky="ew")
        
        table_card.grid_rowconfigure(0, weight=1)
        table_card.grid_columnconfigure(0, weight=1)

        # Bind events
        self.tree.bind("<Double-1>", self.on_treeview_double_click)
        self.tree.bind("<Button-1>", self.on_treeview_click)
        column_widths = {
            "Gmail": 150,
            "Entry Date": 90,
            "Month": 70,
            "Year": 50,
            "Company Unit": 90,
            "Date": 90,
            "Inverter 1": 70,
            "Inverter 2": 70,
            "Inverter 3": 70,
            "Inverter 4": 70,
            "Old total": 70,
            "New Solar Inverter": 110,
            "Total Generated": 100,
            "Unit": 50,
            "Remark": 120,
            "Document": 180
        }

        # Apply column configurations
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=column_widths[c], minwidth=column_widths[c])

        # Scrollbars
        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        # Layout with proper scrollbar positioning
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        
        # Configure grid weights for proper expansion
        table_card.grid_columnconfigure(0, weight=1)
        table_card.grid_rowconfigure(0, weight=1)

        # Bind events
        self.tree.bind("<Double-1>", self.on_treeview_double_click)
        self.tree.bind("<Button-1>", self.on_treeview_click)

        # Bottom button frame with fixed height
        bottom_frame = tk.Frame(self.view_tab, bg=BACKGROUND_COLOR, height=50)
        bottom_frame.pack(fill="x", padx=10, pady=10)
        bottom_frame.pack_propagate(False)  # Prevent frame from shrinking

        # Navigation buttons
        nav_frame = tk.Frame(bottom_frame, bg=BACKGROUND_COLOR)
        nav_frame.pack(expand=True)

        buttons = [
            ("Refresh", self.refresh_table, PRIMARY_COLOR),
            ("Export to Excel", self.export_to_excel, PRIMARY_COLOR),
            ("Back to Home", lambda: self.controller.show_frame("HomePage"), DANGER_COLOR)
        ]

        for text, command, color in buttons:
            btn = tk.Button(nav_frame, text=text, command=command,
                           bg=color, fg="white", font=(FONT_FAMILY,12,"bold"),
                           relief="raised", bd=2, padx=20, pady=10)
            btn.pack(side="left", padx=5)
            add_hover(btn, color, PRIMARY_HOVER if color == PRIMARY_COLOR else DANGER_HOVER)

        # Initial refresh
        self.refresh_table()

    def update_totals(self, *args):
        """Update the Old total and Total Generated fields based on inverter values"""
        try:
            # Calculate old total (sum of inverters)
            inverter_values = []
            for var in self.inverter_vars:
                try:
                    value = float(var.get() or 0)
                    inverter_values.append(value)
                except ValueError:
                    inverter_values.append(0)
            
            old_total = sum(inverter_values)
            self.old_total_var.set(f"{old_total:.2f}")

            # Calculate total generated (old total + new solar inverter)
            try:
                new_solar = float(self.new_solar_var.get() or 0)
            except ValueError:
                new_solar = 0

            total_generated = old_total + new_solar
            self.total_generated_var.set(f"{total_generated:.2f}")

        except Exception as e:
            logging.error(f"Error updating totals: {str(e)}")

    def upload_document(self):
        fp = filedialog.askopenfilename(
            filetypes=[
                ("All files","*.*"),
                ("PDF","*.pdf"),
                ("Excel","*.xlsx;*.xls"),
                ("Images","*.png;*.jpg;*.jpeg")
            ],
            title="Select document"
        )
        if not fp:
            return
        role = "Admin" if self.controller.user_role == "Admin" else "User"
        meta = DocumentManagementSystem.save_document(
            fp, self.unit_var.get(), self.current_date_label.cget("text"),
            "Solar", "Solar", self.controller.email, role
        )
        self.document_var.set(meta["file_path"])
        messagebox.showinfo("File Saved", f"Saved to:\n{meta['file_path']}")

    def edit_record(self):
        # Check user role for edit permission
        if self.controller.user_role not in ["Admin", "Manager"]:
            messagebox.showerror("Access Denied", "Only Admin and Manager can edit records.")
            return
            
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("Warning", "Please select a record to edit")
            return
        values = self.tree.item(selected_items[0])["values"]
        dialog = EditSolarDialog(self, values)
        self.wait_window(dialog)
        if dialog.result:
            self.refresh_table()

    def delete_record(self):
        # Check user role for delete permission
        if self.controller.user_role not in ["Admin", "Manager"]:
            messagebox.showerror("Access Denied", "Only Admin and Manager can delete records.")
            return
            
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("Warning", "Please select a record to delete")
            return
        if not messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this record?"):
            return
        
        values = self.tree.item(selected_items[0])["values"]
        cfg = system_config["database"]["mssql"]
        conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
        if not conn:
            return
        try:
            cur = conn.cursor()
            sql = """
            DELETE FROM solar_energy_data 
            WHERE gmail = ? AND entry_date = ? AND company_unit = ? AND date = ?
            """
            # Use the utility to handle both string and date
            entry_date = to_date_str(values[1])
            date = to_date_str(values[5])
            cur.execute(sql, (values[0], entry_date, values[4], date))
            conn.commit()
            messagebox.showinfo("Success", "Record deleted successfully")
            self.refresh_table()
        except Exception as e:
            logging.error("Error deleting solar data: " + str(e))
            messagebox.showerror("Error", f"Failed to delete record: {str(e)}")
        finally:
            conn.close()

    def on_treeview_click(self, event):
        """Handle single click on treeview item - check if document column was clicked"""
        item = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        
        if item and column:
            # Get the column index (column is returned as '#1', '#2', etc.)
            col_index = int(column[1:]) - 1  # Convert '#1' to 0, '#2' to 1, etc.
            
            # Document column is the last column (index 15)
            if col_index == 15:  # Document column
                values = self.tree.item(item, "values")
                if values and values[15]:  # If document path exists
                    self.open_document(values[15])

    def open_document(self, document_path):
        """Open the document file"""
        try:
            if document_path and os.path.exists(document_path):
                # Use os.startfile on Windows to open the file with default application
                os.startfile(document_path)
            else:
                messagebox.showwarning("File Not Found", f"Document file not found:\n{document_path}")
        except Exception as e:
            logging.error(f"Error opening document: {str(e)}")
            messagebox.showerror("Error", f"Failed to open document:\n{str(e)}")

    def on_treeview_double_click(self, event):
        item = self.tree.selection()[0]
        values = self.tree.item(item)["values"]
        document_path = values[-1]
        if document_path and os.path.exists(document_path):
            os.startfile(document_path)
        else:
            messagebox.showwarning("Warning", "Document not found")

    def export_to_excel(self):
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Export to Excel"
        )
        if not filename:
            return
            
        try:
            data = []
            columns = [
                "Gmail", "Entry Date", "Month", "Year", "Company Unit", "Date",
                "Inverter 1", "Inverter 2", "Inverter 3", "Inverter 4",
                "Old Total", "New Solar Inverter", "Total Generated",
                "Unit Type", "Remark", "Document"
            ]
            
            for item in self.tree.get_children():
                values = self.tree.item(item)["values"]
                data.append(values)
                
            df = pd.DataFrame(data, columns=columns)
            df.to_excel(filename, index=False)
            messagebox.showinfo("Success", "Data exported successfully")
            
        except Exception as e:
            logging.error("Error exporting to Excel: " + str(e))
            messagebox.showerror("Error", f"Failed to export data: {str(e)}")

    def submit_data(self):
        try:
            # Validate required fields
            if not all([self.date_var.get().strip(), self.unit_var.get().strip(),
                       self.month_var.get().strip(), self.year_var.get().strip()]):
                messagebox.showerror("Error", "Please fill all required fields.")
                return

            if not self.document_var.get():
                messagebox.showerror("Error", "Please upload a document.")
                return

            # Get values
            values = [
                self.controller.email,  # Gmail
                self.current_date_label.cget("text"),  # Entry Date
                self.month_var.get(),  # Month
                self.year_var.get(),  # Year
                self.unit_var.get(),  # Company Unit
                self.date_var.get(),  # Date
                self.inverter_vars[0].get() or "0",  # Inverter 1
                self.inverter_vars[1].get() or "0",  # Inverter 2
                self.inverter_vars[2].get() or "0",  # Inverter 3
                self.inverter_vars[3].get() or "0",  # Inverter 4
                self.old_total_var.get() or "0",  # Old total
                self.new_solar_var.get() or "0",  # New Solar Inverter
                self.total_generated_var.get() or "0",  # Total Generated
                self.unit_var_solar.get(),  # Unit
                self.remark_var.get(),  # Remark
                self.document_var.get()  # Document
            ]

            # Save to database
            cfg = system_config["database"]["mssql"]
            conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
            if not conn:
                return

            try:
                cur = conn.cursor()
                insert_sql = """
                INSERT INTO solar_energy_data (
                    gmail, entry_date, month, year, company_unit, date,
                    inverter1, inverter2, inverter3, inverter4,
                    old_total, new_solar_inverter, total_generated,
                    unit_type, remark, document
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """
                cur.execute(insert_sql, values)
                conn.commit()
                messagebox.showinfo("Success", "Solar energy data saved successfully!")
                self.clear_form()
            except Exception as e:
                logging.error("Error saving solar data: " + str(e))
                messagebox.showerror("Error", f"Failed to save data: {str(e)}")
            finally:
                conn.close()

        except Exception as e:
            logging.error("Solar data submission error: " + str(e))
            messagebox.showerror("Error", f"An error occurred: {str(e)}")

    def clear_form(self):
        self.date_var.set("")
        for var in self.inverter_vars:
            var.set("")
        self.old_total_var.set("")
        self.new_solar_var.set("")
        self.total_generated_var.set("")
        self.remark_var.set("")
        self.document_var.set("")

    def apply_filters(self):
        cfg = system_config["database"]["mssql"]
        conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
        if not conn:
            return
        try:
            cur = conn.cursor()
            where_clauses = []
            params = []
            if self.filter_vars["unit"].get() != "All":
                where_clauses.append("company_unit = ?")
                params.append(self.filter_vars["unit"].get())
            if self.filter_vars["month"].get() != "All":
                where_clauses.append("month = ?")
                params.append(self.filter_vars["month"].get())
            if self.filter_vars["year"].get() != "All":
                where_clauses.append("year = ?")
                params.append(self.filter_vars["year"].get())

            where_sql = " AND ".join(where_clauses) if where_clauses else "1=1"
            sql = f"""
            SELECT gmail, entry_date, month, year, company_unit, date,
                   inverter1, inverter2, inverter3, inverter4,
                   old_total, new_solar_inverter, total_generated,
                   unit_type, remark, document
            FROM solar_energy_data
            WHERE {where_sql}
            ORDER BY entry_date DESC
            """
            cur.execute(sql, params)
            rows = cur.fetchall()
            for item in self.tree.get_children():
                self.tree.delete(item)
            for row in rows:
                # Convert all date/datetime fields to string
                row_list = list(row)
                # entry_date (index 1) and date (index 5) may be date/datetime
                for idx in [1, 5]:
                    if hasattr(row_list[idx], 'strftime'):
                        row_list[idx] = row_list[idx].strftime("%Y-%m-%d")
                self.tree.insert("", "end", values=row_list)
        except Exception as e:
            logging.error("Error filtering solar data: " + str(e))
            messagebox.showerror("Error", f"Failed to filter data: {str(e)}")
        finally:
            conn.close()

    def refresh_table(self):
        cfg = system_config["database"]["mssql"]
        conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
        if not conn:
            return
        try:
            cur = conn.cursor()
            sql = """
            SELECT gmail, entry_date, month, year, company_unit, date,
                   inverter1, inverter2, inverter3, inverter4,
                   old_total, new_solar_inverter, total_generated,
                   unit_type, remark, document
            FROM solar_energy_data
            ORDER BY entry_date DESC
            """
            cur.execute(sql)
            rows = cur.fetchall()
            for item in self.tree.get_children():
                self.tree.delete(item)
            for row in rows:
                # Convert all date/datetime fields to string
                row_list = list(row)
                # entry_date (index 1) and date (index 5) may be date/datetime
                for idx in [1, 5]:
                    if hasattr(row_list[idx], 'strftime'):
                        row_list[idx] = row_list[idx].strftime("%Y-%m-%d")
                self.tree.insert("", "end", values=row_list)
        except Exception as e:
            logging.error("Error refreshing solar data: " + str(e))
            messagebox.showerror("Error", f"Failed to refresh data: {str(e)}")
        finally:
            conn.close()

class EditSolarDialog(tk.Toplevel):
    def __init__(self, parent_page, values):
        super().__init__(parent_page)
        self.title("Edit Solar Record")
        self.parent_page = parent_page
        self.values = values

        # Create form
        form_frame = tk.Frame(self)
        form_frame.pack(padx=10, pady=10)

        # Labels and entries
        labels = ["Date:", "Inverter 1:", "Inverter 2:", "Inverter 3:", "Inverter 4:",
                 "Old Total:", "New Solar Inverter:", "Total Generated:", "Remark:", "Document:"]
        
        self.date_var = tk.StringVar(value=values[5])
        self.inverter_vars = [tk.StringVar(value=values[6+i]) for i in range(4)]
        self.old_total_var = tk.StringVar(value=values[10])
        self.new_solar_var = tk.StringVar(value=values[11])
        self.total_generated_var = tk.StringVar(value=values[12])
        self.remark_var = tk.StringVar(value=values[14])
        self.document_var = tk.StringVar(value=values[15])
        
        # Date entry
        tk.Label(form_frame, text=labels[0]).grid(row=0, column=0, padx=5, pady=5, sticky="e")
        tk.Entry(form_frame, textvariable=self.date_var, width=20).grid(row=0, column=1, padx=5, pady=5)
        
        # Inverter entries
        for i in range(4):
            tk.Label(form_frame, text=labels[i+1]).grid(row=i+1, column=0, padx=5, pady=5, sticky="e")
            entry = NumericEntry(form_frame, textvariable=self.inverter_vars[i], width=20)
            entry.grid(row=i+1, column=1, padx=5, pady=5)
            entry.bind('<KeyRelease>', self.update_totals)
            
        # Old total (read-only)
        tk.Label(form_frame, text=labels[5]).grid(row=5, column=0, padx=5, pady=5, sticky="e")
        ttk.Entry(form_frame, textvariable=self.old_total_var, width=20, state='readonly').grid(row=5, column=1, padx=5, pady=5)
        
        # New solar inverter
        tk.Label(form_frame, text=labels[6]).grid(row=6, column=0, padx=5, pady=5, sticky="e")
        entry = NumericEntry(form_frame, textvariable=self.new_solar_var, width=20)
        entry.grid(row=6, column=1, padx=5, pady=5)
        entry.bind('<KeyRelease>', self.update_totals)
        
        # Total generated (read-only)
        tk.Label(form_frame, text=labels[7]).grid(row=7, column=0, padx=5, pady=5, sticky="e")
        ttk.Entry(form_frame, textvariable=self.total_generated_var, width=20, state='readonly').grid(row=7, column=1, padx=5, pady=5)
        
        # Remark
        tk.Label(form_frame, text=labels[8]).grid(row=8, column=0, padx=5, pady=5, sticky="e")
        tk.Entry(form_frame, textvariable=self.remark_var, width=20).grid(row=8, column=1, padx=5, pady=5)
        
        # Document
        tk.Label(form_frame, text=labels[9]).grid(row=9, column=0, padx=5, pady=5, sticky="e")
        doc_frame = tk.Frame(form_frame)
        doc_frame.grid(row=9, column=1, padx=5, pady=5, sticky="w")
        tk.Entry(doc_frame, textvariable=self.document_var, width=20).pack(side="left")
        tk.Button(doc_frame, text="Upload", command=self.upload_document,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,10)).pack(side="left", padx=5)

        # Calculate initial totals
        self.update_totals()
        
        # Save button
        tk.Button(form_frame, text="Save Changes", command=self.save_changes,
                  bg=PRIMARY_COLOR, fg="white", font=(FONT_FAMILY,12), padx=10, pady=5).grid(row=10, column=0, columnspan=2, pady=10)

    def update_totals(self, *args):
        """Update the Old total and Total Generated fields based on inverter values"""
        try:
            # Calculate old total (sum of inverters)
            inverter_values = []
            for var in self.inverter_vars:
                try:
                    value = float(var.get() or 0)
                    inverter_values.append(value)
                except ValueError:
                    inverter_values.append(0)
            
            old_total = sum(inverter_values)
            self.old_total_var.set(f"{old_total:.2f}")

            # Calculate total generated (old total + new solar inverter)
            try:
                new_solar = float(self.new_solar_var.get() or 0)
            except ValueError:
                new_solar = 0

            total_generated = old_total + new_solar
            self.total_generated_var.set(f"{total_generated:.2f}")

        except Exception as e:
            logging.error(f"Error updating totals in edit dialog: {str(e)}")

    def upload_document(self):
        fp = filedialog.askopenfilename(
            filetypes=[
                ("All files","*.*"),
                ("PDF","*.pdf"),
                ("Excel","*.xlsx;*.xls"),
                ("Images","*.png;*.jpg;*.jpeg")
            ],
            title="Select document"
        )
        if not fp:
            return
        role = "Admin" if self.parent_page.controller.user_role == "Admin" else "User"
        meta = DocumentManagementSystem.save_document(
            fp, self.values[4], self.values[1],  # unit and entry_date
            "Solar", "Solar", self.parent_page.controller.email, role
        )
        self.document_var.set(meta["file_path"])
        messagebox.showinfo("File Saved", f"Saved to:\n{meta['file_path']}")

    def save_changes(self):
        try:
            # Calculate old total and total generated
            self.update_totals()
            
            cfg = system_config["database"]["mssql"]
            conn = connect_mssql(cfg["server"], cfg["database"], cfg["user"], cfg["password"])
            if not conn:
                return

            try:
                cur = conn.cursor()
                update_sql = """
                UPDATE solar_energy_data
                SET date = ?, inverter1 = ?, inverter2 = ?, inverter3 = ?, inverter4 = ?,
                    old_total = ?, new_solar_inverter = ?, total_generated = ?,
                    remark = ?, document = ?
                WHERE gmail = ? AND entry_date = ? AND company_unit = ? AND date = ?
                """
                params = (
                    self.date_var.get(),  # date
                    self.inverter_vars[0].get() or "0",  # inverter1
                    self.inverter_vars[1].get() or "0",  # inverter2
                    self.inverter_vars[2].get() or "0",  # inverter3
                    self.inverter_vars[3].get() or "0",  # inverter4
                    self.old_total_var.get(),  # old_total
                    self.new_solar_var.get() or "0",  # new_solar_inverter
                    self.total_generated_var.get(),  # total_generated
                    self.remark_var.get(),  # remark
                    self.document_var.get(),  # document
                    self.values[0],  # gmail
                    self.values[1],  # entry_date
                    self.values[4],  # company_unit
                    self.values[5]   # original date
                )
                cur.execute(update_sql, params)
                conn.commit()
                self.result = True
                messagebox.showinfo("Success", "Record updated successfully.")
                self.destroy()
            except Exception as e:
                logging.error("Error updating solar data: " + str(e))
                messagebox.showerror("Error", f"Failed to update record: {str(e)}")
            finally:
                conn.close()
        except Exception as e:
            logging.error("Solar data update error: " + str(e))
            messagebox.showerror("Error", f"An error occurred: {str(e)}")

# Utility for date string conversion

def to_date_str(val):
    if isinstance(val, str):
        return val  # assume already in correct format
    elif hasattr(val, 'strftime'):
        return val.strftime("%Y-%m-%d")
    else:
        return str(val)

def reset_data_cache():
    """Reset the data cache to force fresh data loading."""
    global _last_load_time
    _last_load_time = 0

# ---------------- MainApp ----------------
class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("RMX Joss Carbon Tracking System")
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        self.state('zoomed') # Increased window width
        
        # User session variables
        self.email = None
        self.user_role = None
        self.user_company_unit = None

        load_config()

        container = tk.Frame(self)
        container.pack(side="top", fill="both", expand=True)
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)

        self.frames = {}
        for F in (LoginPage, HomePage, AdminPage, DataEntryPage, EmissionDataPage, AnalysisPage, SolarEntryPage, EmployeeCommutePage, PurchaseGoodsAndServicesPage, ProductionDataPage):
            page_name = F.__name__
            frame = F(parent=container, controller=self)
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")
        # register the frame (where other frames are registered)
        self.frames["WastewaterPage"] = WastewaterPage(container, self)
        self.frames["WastewaterPage"].grid(row=0, column=0, sticky="nsew")
        self.frames["WasteManagementPage"] = WasteManagementPage(container, self)
        self.frames["WasteManagementPage"].grid(row=0, column=0, sticky="nsew")
        self.frames["BusinessTravelPage"] = BusinessTravelPage(container, self)
        self.frames["BusinessTravelPage"].grid(row=0, column=0, sticky="nsew")
        self.frames["Scope3Page"] = Scope3Page(container, self)
        self.frames["Scope3Page"].grid(row=0, column=0, sticky="nsew")




        # Initialize database and load data asynchronously
        init_db()
        load_emission_records_async()
        self.show_frame("LoginPage")
        
        # Handle app shutdown
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

    def on_closing(self):
        """Clean up resources before closing."""
        self.quit()
        self.destroy()

    def show_frame(self, page_name):
        # Check role-based access control
        if page_name == "AdminPage" and self.user_role != "Admin":
            messagebox.showerror("Access Denied", "Only Admin can access this page.")
            return
        elif page_name in ["EmissionDataPage", "AnalysisPage", "ProductionDataPage"] and self.user_role not in ["Admin", "Manager"]:
            messagebox.showerror("Access Denied", "Only Admin and Manager can access this page.")
            return
            
        frame = self.frames[page_name]
        
        # Update user label if available
        if hasattr(frame, "user_label"):
            frame.user_label.config(text=f"User: {self.email}")
        
        # Only refresh data when actually needed
        if page_name == "EmissionDataPage":
            if hasattr(frame, 'update_edit_delete_buttons'):
                frame.update_edit_delete_buttons()
            # Use async loading to avoid blocking UI
            if not hasattr(frame, '_data_loaded') or not frame._data_loaded:
                frame._data_loaded = True
                load_emission_records_async(lambda: frame.refresh_table() if hasattr(frame, 'refresh_table') else None)
        elif page_name == "EmployeeCommutePage":
            if hasattr(frame, '_load_emission_data'):
                # Only load if not already loaded
                if not hasattr(frame, '_data_loaded') or not frame._data_loaded:
                    frame._data_loaded = True
                    frame._process_all_commute_data()
                    frame._load_emission_data()
        elif page_name == "PurchaseGoodsAndServicesPage":
            if hasattr(frame, '_load_data_if_needed'):
                # Load data if not already loaded
                frame._load_data_if_needed()
        elif page_name == "ProductionDataPage":
            if hasattr(frame, '_load_data_if_needed'):
                frame._load_data_if_needed()
        elif page_name == "AnalysisPage":
            # For Analysis page, just update KPIs and summary quickly
            # Charts will load asynchronously
            if hasattr(frame, 'update_analysis'):
                # Only update if data has changed or charts not loaded
                if not hasattr(frame, '_charts_loaded') or not frame._charts_loaded:
                    frame.update_analysis()
                else:
                    # Just update KPIs and summary quickly
                    frame._update_kpis_and_summary()
        else:
            # For other pages, just show without data refresh
            pass
            
        frame.tkraise()

    def logout(self):
        self.email = None
        self.user_role = None
        self.user_company_unit = None
        if "LoginPage" in self.frames:
             self.frames["LoginPage"].reset()
        self.show_frame("LoginPage")

# ---------------- MainApp ----------------

if __name__ == "__main__":
    app = MainApp()
    app.mainloop()
