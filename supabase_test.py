"""
בדיקת היתכנות לחיבור Supabase
================================
קובץ זה בודק חיבור בסיסי ל-Supabase.

לפני הרצה:
1. התקן את הספרייה: pip install supabase
2. צור חשבון ב-https://supabase.com
3. צור פרויקט חדש
4. העתק את ה-URL וה-API Key מ-Settings > API
5. עדכן את המשתנים למטה
"""

# === הגדרות חיבור ===
# ייבוא מקובץ config.py
from config import SUPABASE_URL, SUPABASE_KEY

# === בדיקה ===
def test_connection():
    """בדיקת חיבור בסיסית"""
    try:
        from supabase import create_client, Client

        print("מתחבר ל-Supabase...")
        supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

        print("✓ החיבור הצליח!")
        print(f"  URL: {SUPABASE_URL}")

        return supabase

    except ImportError:
        print("✗ ספריית supabase לא מותקנת")
        print("  הרץ: pip install supabase")
        return None

    except Exception as e:
        print(f"✗ שגיאת חיבור: {e}")
        return None


def test_table_operations(supabase):
    """בדיקת פעולות CRUD בסיסיות"""
    if not supabase:
        return

    print("\n--- בדיקת פעולות ---")

    # ניסיון לקרוא מטבלה (גם אם לא קיימת, זה יראה לנו את התגובה)
    try:
        result = supabase.table("test_table").select("*").limit(1).execute()
        print(f"✓ קריאה הצליחה: {result}")
    except Exception as e:
        print(f"  טבלת test_table לא קיימת (זה צפוי): {e}")


def show_required_tables():
    """הצגת הטבלאות שצריך ליצור ב-Supabase"""
    print("\n" + "="*50)
    print("טבלאות נדרשות ב-Supabase:")
    print("="*50)

    tables = {
        "billings": """
CREATE TABLE billings (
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
);""",

        "clients": """
CREATE TABLE clients (
    id BIGSERIAL PRIMARY KEY,
    category TEXT NOT NULL,
    client_name TEXT NOT NULL,
    client_number TEXT,
    created_at TIMESTAMPTZ DEFAULT NOW()
);""",

        "audit_tracking": """
CREATE TABLE audit_tracking (
    id BIGSERIAL PRIMARY KEY,
    client_name TEXT NOT NULL,
    client_number TEXT NOT NULL,
    material_received_date TEXT,
    draft_sent_date TEXT,
    report_signed_date TEXT,
    notes TEXT,
    created_at TIMESTAMPTZ DEFAULT NOW(),
    updated_at TIMESTAMPTZ DEFAULT NOW()
);""",

        "tax_tracking": """
CREATE TABLE tax_tracking (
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
);""",

        "work_hours": """
CREATE TABLE work_hours (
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
);""",

        "todos": """
CREATE TABLE todos (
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
);"""
    }

    for table_name, sql in tables.items():
        print(f"\n-- {table_name} --")
        print(sql)


def show_example_database_class():
    """הצגת דוגמה למחלקת database עם Supabase"""
    print("\n" + "="*50)
    print("דוגמה למחלקת SupabaseDatabase:")
    print("="*50)

    example = '''
from supabase import create_client, Client
from typing import Optional, List, Dict, Any

class SupabaseDatabase:
    """מחלקת מסד נתונים מבוססת Supabase"""

    def __init__(self, url: str, key: str):
        self.client: Client = create_client(url, key)

    # === Billings ===

    def add_billing(self, date: str, client_name: str, client_number: str,
                    work_type: str, friend_name: str = None,
                    work_description: str = None, amount: float = None,
                    notes: str = None) -> Dict:
        """הוספת רשומת חיוב"""
        data = {
            "date": date,
            "client_name": client_name,
            "client_number": client_number,
            "work_type": work_type,
            "friend_name": friend_name,
            "work_description": work_description,
            "amount": amount,
            "notes": notes
        }
        result = self.client.table("billings").insert(data).execute()
        return result.data[0] if result.data else None

    def get_all_billings(self) -> List[Dict]:
        """קבלת כל החיובים"""
        result = self.client.table("billings")\\
            .select("*")\\
            .order("date", desc=True)\\
            .execute()
        return result.data

    def get_billing_by_id(self, billing_id: int) -> Optional[Dict]:
        """קבלת חיוב לפי ID"""
        result = self.client.table("billings")\\
            .select("*")\\
            .eq("id", billing_id)\\
            .single()\\
            .execute()
        return result.data

    def update_billing(self, billing_id: int, **kwargs) -> Dict:
        """עדכון חיוב"""
        result = self.client.table("billings")\\
            .update(kwargs)\\
            .eq("id", billing_id)\\
            .execute()
        return result.data[0] if result.data else None

    def delete_billing(self, billing_id: int) -> bool:
        """מחיקת חיוב"""
        result = self.client.table("billings")\\
            .delete()\\
            .eq("id", billing_id)\\
            .execute()
        return True

    def search_billings(self, **criteria) -> List[Dict]:
        """חיפוש חיובים"""
        query = self.client.table("billings").select("*")

        for field, value in criteria.items():
            if value:
                query = query.ilike(field, f"%{value}%")

        result = query.order("date", desc=True).execute()
        return result.data

    # === Clients ===

    def get_all_clients(self) -> List[Dict]:
        """קבלת כל הלקוחות"""
        result = self.client.table("clients")\\
            .select("*")\\
            .order("category")\\
            .order("client_name")\\
            .execute()
        return result.data

    # ... המשך פונקציות דומות לשאר הטבלאות ...
'''
    print(example)


if __name__ == "__main__":
    print("="*50)
    print("  בדיקת היתכנות: מעבר ל-Supabase")
    print("="*50)

    # בדיקת חיבור
    client = test_connection()

    # בדיקת פעולות
    if client:
        test_table_operations(client)

    # הצגת מה צריך ליצור
    show_required_tables()

    # הצגת דוגמה לקוד
    show_example_database_class()

    print("\n" + "="*50)
    print("סיכום:")
    print("="*50)
    print("""
1. התקן: pip install supabase
2. צור פרויקט ב-supabase.com
3. צור את הטבלאות (SQL למעלה)
4. עדכן SUPABASE_URL ו-SUPABASE_KEY
5. הרץ שוב את הקובץ הזה לבדיקה
    """)
