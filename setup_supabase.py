# -*- coding: utf-8 -*-
"""
סקריפט אתחול Supabase
=====================
יוצר את כל הטבלאות ומייבא לקוחות מקובץ האקסל.

הרצה: python setup_supabase.py
"""

import pandas as pd
import re
from supabase import create_client, Client
from config import SUPABASE_URL, SUPABASE_KEY, CLIENTS_EXCEL_PATH

# SQL statements for creating tables
CREATE_TABLES_SQL = {
    "billings": """
        CREATE TABLE IF NOT EXISTS billings (
            id BIGSERIAL PRIMARY KEY,
            date TEXT NOT NULL,
            client_name TEXT NOT NULL,
            client_number TEXT NOT NULL,
            work_type TEXT NOT NULL,
            friend_name TEXT,
            work_description TEXT,
            amount REAL,
            notes TEXT,
            created_at TIMESTAMPTZ DEFAULT NOW(),
            updated_at TIMESTAMPTZ DEFAULT NOW()
        );
    """,
    "clients": """
        CREATE TABLE IF NOT EXISTS clients (
            id BIGSERIAL PRIMARY KEY,
            category TEXT NOT NULL,
            client_name TEXT NOT NULL,
            client_number TEXT,
            created_at TIMESTAMPTZ DEFAULT NOW()
        );
    """,
    "audit_tracking": """
        CREATE TABLE IF NOT EXISTS audit_tracking (
            id BIGSERIAL PRIMARY KEY,
            client_name TEXT NOT NULL,
            client_number TEXT NOT NULL,
            material_received_date TEXT,
            draft_sent_date TEXT,
            report_signed_date TEXT,
            notes TEXT,
            created_at TIMESTAMPTZ DEFAULT NOW(),
            updated_at TIMESTAMPTZ DEFAULT NOW()
        );
    """,
    "tax_tracking": """
        CREATE TABLE IF NOT EXISTS tax_tracking (
            id BIGSERIAL PRIMARY KEY,
            client_name TEXT NOT NULL,
            client_number TEXT NOT NULL,
            received_from_employee TEXT DEFAULT 'לא',
            financial_report_signed TEXT DEFAULT 'לא',
            keren TEXT DEFAULT 'לא',
            sent_to_silvia TEXT DEFAULT 'לא',
            sent_for_client_signature_date TEXT,
            received_signed_from_client_date TEXT,
            section_62_signed TEXT DEFAULT 'לא',
            sent_to_sigal TEXT DEFAULT 'לא',
            notes TEXT,
            created_at TIMESTAMPTZ DEFAULT NOW(),
            updated_at TIMESTAMPTZ DEFAULT NOW()
        );
    """,
    "work_hours": """
        CREATE TABLE IF NOT EXISTS work_hours (
            id BIGSERIAL PRIMARY KEY,
            date TEXT NOT NULL,
            client_name TEXT NOT NULL,
            client_number TEXT,
            work_type TEXT NOT NULL,
            work_type_detail TEXT,
            hours INTEGER DEFAULT 0,
            minutes INTEGER DEFAULT 0,
            notes TEXT,
            created_at TIMESTAMPTZ DEFAULT NOW(),
            updated_at TIMESTAMPTZ DEFAULT NOW()
        );
    """,
    "todos": """
        CREATE TABLE IF NOT EXISTS todos (
            id BIGSERIAL PRIMARY KEY,
            created_datetime TEXT NOT NULL,
            task_description TEXT NOT NULL,
            due_datetime TEXT,
            assign_to_employee TEXT DEFAULT 'לא',
            employee_name TEXT,
            needs_reminder TEXT DEFAULT 'לא',
            reminder_datetime TEXT,
            status TEXT DEFAULT 'פתוח',
            reminder_shown TEXT DEFAULT 'לא',
            overdue_shown TEXT DEFAULT 'לא',
            created_at TIMESTAMPTZ DEFAULT NOW(),
            updated_at TIMESTAMPTZ DEFAULT NOW()
        );
    """
}

# RLS policies
RLS_POLICIES = """
-- Enable RLS on all tables
ALTER TABLE billings ENABLE ROW LEVEL SECURITY;
ALTER TABLE clients ENABLE ROW LEVEL SECURITY;
ALTER TABLE audit_tracking ENABLE ROW LEVEL SECURITY;
ALTER TABLE tax_tracking ENABLE ROW LEVEL SECURITY;
ALTER TABLE work_hours ENABLE ROW LEVEL SECURITY;
ALTER TABLE todos ENABLE ROW LEVEL SECURITY;

-- Create policies for authenticated access
CREATE POLICY "Allow all for anon" ON billings FOR ALL USING (true);
CREATE POLICY "Allow all for anon" ON clients FOR ALL USING (true);
CREATE POLICY "Allow all for anon" ON audit_tracking FOR ALL USING (true);
CREATE POLICY "Allow all for anon" ON tax_tracking FOR ALL USING (true);
CREATE POLICY "Allow all for anon" ON work_hours FOR ALL USING (true);
CREATE POLICY "Allow all for anon" ON todos FOR ALL USING (true);
"""


def get_parent_name(client_name: str) -> str:
    """
    מחזיר את שם חברת האם מתוך שם הלקוח.
    לדוגמה: "לקוח-0001-01" -> "לקוח-0001"
    """
    # Pattern: name-number-subnumber -> return name-number
    match = re.match(r'^(.+?-\d+)(?:-\d+)?$', client_name)
    if match:
        return match.group(1)
    return client_name


def is_parent_company(client_name: str) -> bool:
    """
    בודק אם זו חברת אם (ללא מספר נוסף).
    לדוגמה: "לקוח-0001" -> True, "לקוח-0001-01" -> False
    """
    # Pattern: name-number (exactly one number suffix)
    return bool(re.match(r'^.+?-\d+$', client_name))


def create_tables(supabase: Client):
    """יוצר את כל הטבלאות"""
    print("\n=== יצירת טבלאות ===")

    for table_name, sql in CREATE_TABLES_SQL.items():
        try:
            # Using RPC to execute raw SQL
            supabase.rpc('exec_sql', {'sql': sql}).execute()
            print(f"  [OK] {table_name}")
        except Exception as e:
            # Table might already exist or we need to create via dashboard
            print(f"  [!] {table_name} - {e}")

    print("\nהערה: אם הטבלאות לא נוצרו, יש ליצור אותן דרך Supabase Dashboard")
    print("      (SQL Editor -> New Query -> הדבק את ה-SQL)")


def check_tables_exist(supabase: Client) -> dict:
    """בודק אילו טבלאות קיימות"""
    print("\n=== בדיקת טבלאות קיימות ===")

    tables = {}
    for table_name in CREATE_TABLES_SQL.keys():
        try:
            result = supabase.table(table_name).select("*").limit(1).execute()
            tables[table_name] = True
            print(f"  [OK] {table_name} קיימת")
        except Exception as e:
            tables[table_name] = False
            print(f"  [X] {table_name} לא קיימת")

    return tables


def import_clients_from_excel(supabase: Client):
    """מייבא לקוחות מקובץ האקסל"""
    print("\n=== ייבוא לקוחות מאקסל ===")

    try:
        # Read Excel file
        df = pd.read_excel(CLIENTS_EXCEL_PATH)
        print(f"  קובץ נטען: {len(df)} שורות")

        # Get the actual column names (skip header rows)
        # Find the row with "שם לקוח" header
        header_row = None
        for i, row in df.iterrows():
            if 'שם לקוח' in str(row.values):
                header_row = i
                break

        if header_row is not None:
            # Re-read with correct header
            df = pd.read_excel(CLIENTS_EXCEL_PATH, header=header_row)

        # Clean column names
        df.columns = ['client_name', 'client_number'] if len(df.columns) >= 2 else df.columns

        # Remove empty rows
        df = df.dropna(subset=['client_name'])
        df = df[df['client_name'].str.strip() != '']

        print(f"  לקוחות תקינים: {len(df)}")

        # Check if clients table is empty
        existing = supabase.table("clients").select("*").limit(1).execute()
        if existing.data:
            print("  [!] טבלת לקוחות כבר מכילה נתונים")
            response = input("  האם למחוק ולהתחיל מחדש? (y/n): ")
            if response.lower() == 'y':
                supabase.table("clients").delete().neq("id", 0).execute()
                print("  [OK] נתונים קיימים נמחקו")
            else:
                print("  [!] דילוג על ייבוא")
                return

        # Prepare data for insert
        clients_data = []
        current_category = None

        for _, row in df.iterrows():
            client_name = str(row['client_name']).strip()
            client_number = str(row['client_number']).strip() if pd.notna(row['client_number']) else ''

            # Skip header row
            if client_name == 'שם לקוח':
                continue

            # Determine category
            if is_parent_company(client_name):
                current_category = client_name

            category = current_category or client_name

            clients_data.append({
                "category": category,
                "client_name": client_name,
                "client_number": client_number
            })

        # Insert in batches
        batch_size = 100
        total_inserted = 0

        for i in range(0, len(clients_data), batch_size):
            batch = clients_data[i:i + batch_size]
            result = supabase.table("clients").insert(batch).execute()
            total_inserted += len(batch)
            print(f"  [{total_inserted}/{len(clients_data)}] לקוחות יובאו")

        print(f"\n  [OK] סה\"כ יובאו {total_inserted} לקוחות")

        # Show categories
        categories = set(c['category'] for c in clients_data)
        print(f"  [OK] {len(categories)} קטגוריות (חברות אם)")

    except FileNotFoundError:
        print(f"  [X] קובץ לא נמצא: {CLIENTS_EXCEL_PATH}")
    except Exception as e:
        print(f"  [X] שגיאה: {e}")


def print_sql_for_dashboard():
    """מדפיס את ה-SQL ליצירה ידנית ב-Dashboard"""
    print("\n" + "="*60)
    print("SQL ליצירת טבלאות (להרצה ב-Supabase Dashboard):")
    print("="*60)

    for table_name, sql in CREATE_TABLES_SQL.items():
        print(f"\n-- {table_name}")
        print(sql)

    print("\n-- Row Level Security")
    print(RLS_POLICIES)


def main():
    print("="*50)
    print("  אתחול Supabase - מערכת ניהול חיובים")
    print("="*50)

    # Connect to Supabase
    print("\nמתחבר ל-Supabase...")
    try:
        supabase = create_client(SUPABASE_URL, SUPABASE_KEY)
        print("[OK] החיבור הצליח")
    except Exception as e:
        print(f"[X] שגיאת חיבור: {e}")
        return

    # Check existing tables
    tables = check_tables_exist(supabase)

    # If tables don't exist, show SQL
    missing_tables = [t for t, exists in tables.items() if not exists]
    if missing_tables:
        print(f"\n[!] חסרות {len(missing_tables)} טבלאות")
        print_sql_for_dashboard()
        print("\n" + "="*60)
        print("הוראות:")
        print("1. היכנס ל-Supabase Dashboard")
        print("2. לך ל-SQL Editor")
        print("3. צור New Query")
        print("4. הדבק את ה-SQL למעלה והרץ")
        print("5. הרץ סקריפט זה שוב")
        print("="*60)
        return

    # Import clients
    import_clients_from_excel(supabase)

    print("\n" + "="*50)
    print("  האתחול הושלם!")
    print("="*50)


if __name__ == "__main__":
    main()
