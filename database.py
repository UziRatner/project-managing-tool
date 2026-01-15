#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Database management for client billing system - Supabase Version
================================================================
This module provides the same API as the SQLite version but uses Supabase.
"""

from datetime import datetime
from typing import Optional, List, Dict
from supabase import create_client, Client
from config import SUPABASE_URL, SUPABASE_KEY


class BillingDatabase:
    """Manages Supabase database for client billing"""

    def __init__(self, db_name: str = None):
        """Initialize Supabase connection (db_name kept for compatibility)"""
        self.client: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

    # ============ Billing Methods ============

    def add_billing(self, date: str, client_name: str, client_number: str,
                   work_type: str, friend_name: Optional[str] = None,
                   work_description: Optional[str] = None,
                   amount: Optional[float] = None,
                   notes: Optional[str] = None) -> int:
        """Add a new billing record"""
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
        return result.data[0]['id'] if result.data else 0

    def get_all_billings(self) -> List[Dict]:
        """Retrieve all billing records"""
        result = self.client.table("billings")\
            .select("*")\
            .order("date", desc=True)\
            .execute()
        return result.data or []

    def get_billing_by_id(self, billing_id: int) -> Optional[Dict]:
        """Retrieve a specific billing record"""
        result = self.client.table("billings")\
            .select("*")\
            .eq("id", billing_id)\
            .execute()
        return result.data[0] if result.data else None

    def update_billing(self, billing_id: int, **kwargs) -> bool:
        """Update a billing record"""
        if not kwargs:
            return False

        # Filter out 'id' if present
        update_data = {k: v for k, v in kwargs.items() if k != 'id'}
        update_data['updated_at'] = datetime.now().isoformat()

        result = self.client.table("billings")\
            .update(update_data)\
            .eq("id", billing_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def delete_billing(self, billing_id: int) -> bool:
        """Delete a billing record"""
        result = self.client.table("billings")\
            .delete()\
            .eq("id", billing_id)\
            .execute()
        return True

    def search_billings(self, **criteria) -> List[Dict]:
        """Search billings by various criteria"""
        query = self.client.table("billings").select("*")

        for key, value in criteria.items():
            if value:
                query = query.ilike(key, f"%{value}%")

        result = query.order("date", desc=True).execute()
        return result.data or []

    # ============ Client Management Methods ============

    def add_client(self, category: str, client_name: str, client_number: Optional[str] = None) -> int:
        """Add a new client"""
        data = {
            "category": category,
            "client_name": client_name,
            "client_number": client_number or ""
        }
        result = self.client.table("clients").insert(data).execute()
        return result.data[0]['id'] if result.data else 0

    def get_all_clients(self) -> List[Dict]:
        """Retrieve all clients"""
        result = self.client.table("clients")\
            .select("*")\
            .order("category")\
            .order("client_name")\
            .execute()
        return result.data or []

    def get_clients_by_category(self, category: str) -> List[Dict]:
        """Retrieve clients by category"""
        result = self.client.table("clients")\
            .select("*")\
            .eq("category", category)\
            .order("client_name")\
            .execute()
        return result.data or []

    def get_all_categories(self) -> List[str]:
        """Get list of all unique categories"""
        result = self.client.table("clients")\
            .select("category")\
            .execute()

        if result.data:
            categories = sorted(set(row['category'] for row in result.data))
            return categories
        return []

    def delete_all_clients(self) -> bool:
        """Delete all clients (for reimporting)"""
        # Delete all records by using neq with a non-existent condition
        self.client.table("clients").delete().neq("id", 0).execute()
        return True

    def import_clients_from_data(self, clients_data: List[Dict]) -> int:
        """Import multiple clients at once"""
        if not clients_data:
            return 0

        # Prepare data for batch insert
        data = [
            {
                "category": c['category'],
                "client_name": c['client_name'],
                "client_number": c.get('client_number', '')
            }
            for c in clients_data
        ]

        # Insert in batches
        batch_size = 100
        count = 0
        for i in range(0, len(data), batch_size):
            batch = data[i:i + batch_size]
            result = self.client.table("clients").insert(batch).execute()
            count += len(batch)

        return count

    def delete_client(self, client_id: int) -> bool:
        """Delete a single client by ID"""
        result = self.client.table("clients")\
            .delete()\
            .eq("id", client_id)\
            .execute()
        return True

    def get_client_by_name_and_number(self, client_name: str, client_number: str) -> Optional[Dict]:
        """Find client by name and number"""
        result = self.client.table("clients")\
            .select("*")\
            .eq("client_name", client_name)\
            .eq("client_number", client_number)\
            .execute()
        return result.data[0] if result.data else None

    # ===== Audit Tracking Methods =====

    def add_audit_tracking(self, client_name: str, client_number: str,
                          material_received_date: Optional[str] = None,
                          draft_sent_date: Optional[str] = None,
                          report_signed_date: Optional[str] = None,
                          notes: Optional[str] = None) -> int:
        """Add a new audit tracking record"""
        data = {
            "client_name": client_name,
            "client_number": client_number,
            "material_received_date": material_received_date,
            "draft_sent_date": draft_sent_date,
            "report_signed_date": report_signed_date,
            "notes": notes
        }
        result = self.client.table("audit_tracking").insert(data).execute()
        return result.data[0]['id'] if result.data else 0

    def get_all_audit_tracking(self) -> List[Dict]:
        """Retrieve all audit tracking records"""
        result = self.client.table("audit_tracking")\
            .select("*")\
            .order("client_name")\
            .execute()
        return result.data or []

    def get_audit_tracking_by_id(self, audit_id: int) -> Optional[Dict]:
        """Retrieve a single audit tracking record by ID"""
        result = self.client.table("audit_tracking")\
            .select("*")\
            .eq("id", audit_id)\
            .execute()
        return result.data[0] if result.data else None

    def update_audit_tracking(self, audit_id: int, client_name: str, client_number: str,
                             material_received_date: Optional[str] = None,
                             draft_sent_date: Optional[str] = None,
                             report_signed_date: Optional[str] = None,
                             notes: Optional[str] = None) -> bool:
        """Update an existing audit tracking record"""
        data = {
            "client_name": client_name,
            "client_number": client_number,
            "material_received_date": material_received_date,
            "draft_sent_date": draft_sent_date,
            "report_signed_date": report_signed_date,
            "notes": notes,
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("audit_tracking")\
            .update(data)\
            .eq("id", audit_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def delete_audit_tracking(self, audit_id: int) -> bool:
        """Delete an audit tracking record"""
        self.client.table("audit_tracking")\
            .delete()\
            .eq("id", audit_id)\
            .execute()
        return True

    def get_audit_tracking_by_client(self, client_number: str) -> Optional[Dict]:
        """Find audit tracking record by client number"""
        result = self.client.table("audit_tracking")\
            .select("*")\
            .eq("client_number", client_number)\
            .execute()
        return result.data[0] if result.data else None

    # ===== Tax Tracking Methods =====

    def add_tax_tracking(self, client_name: str, client_number: str,
                        received_from_employee: str = 'לא',
                        financial_report_signed: str = 'לא',
                        keren: str = 'לא',
                        sent_to_silvia: str = 'לא',
                        sent_for_client_signature_date: Optional[str] = None,
                        received_signed_from_client_date: Optional[str] = None,
                        section_62_signed: str = 'לא',
                        sent_to_sigal: str = 'לא',
                        notes: Optional[str] = None) -> int:
        """Add a new tax tracking record"""
        data = {
            "client_name": client_name,
            "client_number": client_number,
            "received_from_employee": received_from_employee,
            "financial_report_signed": financial_report_signed,
            "keren": keren,
            "sent_to_silvia": sent_to_silvia,
            "sent_for_client_signature_date": sent_for_client_signature_date,
            "received_signed_from_client_date": received_signed_from_client_date,
            "section_62_signed": section_62_signed,
            "sent_to_sigal": sent_to_sigal,
            "notes": notes
        }
        result = self.client.table("tax_tracking").insert(data).execute()
        return result.data[0]['id'] if result.data else 0

    def get_all_tax_tracking(self) -> List[Dict]:
        """Retrieve all tax tracking records"""
        result = self.client.table("tax_tracking")\
            .select("*")\
            .order("client_name")\
            .execute()
        return result.data or []

    def get_tax_tracking_by_id(self, tax_id: int) -> Optional[Dict]:
        """Retrieve a single tax tracking record by ID"""
        result = self.client.table("tax_tracking")\
            .select("*")\
            .eq("id", tax_id)\
            .execute()
        return result.data[0] if result.data else None

    def get_tax_tracking_by_client(self, client_number: str) -> Optional[Dict]:
        """Find tax tracking record by client number"""
        result = self.client.table("tax_tracking")\
            .select("*")\
            .eq("client_number", client_number)\
            .execute()
        return result.data[0] if result.data else None

    def update_tax_tracking(self, tax_id: int, client_name: str, client_number: str,
                           received_from_employee: str = 'לא',
                           financial_report_signed: str = 'לא',
                           keren: str = 'לא',
                           sent_to_silvia: str = 'לא',
                           sent_for_client_signature_date: Optional[str] = None,
                           received_signed_from_client_date: Optional[str] = None,
                           section_62_signed: str = 'לא',
                           sent_to_sigal: str = 'לא',
                           notes: Optional[str] = None) -> bool:
        """Update an existing tax tracking record"""
        data = {
            "client_name": client_name,
            "client_number": client_number,
            "received_from_employee": received_from_employee,
            "financial_report_signed": financial_report_signed,
            "keren": keren,
            "sent_to_silvia": sent_to_silvia,
            "sent_for_client_signature_date": sent_for_client_signature_date,
            "received_signed_from_client_date": received_signed_from_client_date,
            "section_62_signed": section_62_signed,
            "sent_to_sigal": sent_to_sigal,
            "notes": notes,
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("tax_tracking")\
            .update(data)\
            .eq("id", tax_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def delete_tax_tracking(self, tax_id: int) -> bool:
        """Delete a tax tracking record"""
        self.client.table("tax_tracking")\
            .delete()\
            .eq("id", tax_id)\
            .execute()
        return True

    # ============ Work Hours Methods ============

    def add_work_hours(self, date: str, client_name: str, client_number: str,
                       work_type: str, work_type_detail: Optional[str] = None,
                       hours: int = 0, minutes: int = 0,
                       notes: Optional[str] = None) -> int:
        """Add a new work hours record"""
        data = {
            "date": date,
            "client_name": client_name,
            "client_number": client_number,
            "work_type": work_type,
            "work_type_detail": work_type_detail,
            "hours": hours,
            "minutes": minutes,
            "notes": notes
        }
        result = self.client.table("work_hours").insert(data).execute()
        return result.data[0]['id'] if result.data else 0

    def get_all_work_hours(self) -> List[Dict]:
        """Retrieve all work hours records"""
        result = self.client.table("work_hours")\
            .select("*")\
            .order("date", desc=True)\
            .order("id", desc=True)\
            .execute()
        return result.data or []

    def get_work_hours_by_id(self, record_id: int) -> Optional[Dict]:
        """Retrieve a single work hours record by ID"""
        result = self.client.table("work_hours")\
            .select("*")\
            .eq("id", record_id)\
            .execute()
        return result.data[0] if result.data else None

    def get_work_hours_by_date_range(self, start_date: str, end_date: str) -> List[Dict]:
        """Retrieve work hours records within a date range"""
        result = self.client.table("work_hours")\
            .select("*")\
            .gte("date", start_date)\
            .lte("date", end_date)\
            .order("date", desc=True)\
            .order("id", desc=True)\
            .execute()
        return result.data or []

    def get_work_hours_by_client(self, client_number: str) -> List[Dict]:
        """Retrieve work hours records for a specific client"""
        result = self.client.table("work_hours")\
            .select("*")\
            .eq("client_number", client_number)\
            .order("date", desc=True)\
            .order("id", desc=True)\
            .execute()
        return result.data or []

    def update_work_hours(self, record_id: int, date: str, client_name: str,
                          client_number: str, work_type: str,
                          work_type_detail: Optional[str] = None,
                          hours: int = 0, minutes: int = 0,
                          notes: Optional[str] = None) -> bool:
        """Update an existing work hours record"""
        data = {
            "date": date,
            "client_name": client_name,
            "client_number": client_number,
            "work_type": work_type,
            "work_type_detail": work_type_detail,
            "hours": hours,
            "minutes": minutes,
            "notes": notes,
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("work_hours")\
            .update(data)\
            .eq("id", record_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def delete_work_hours(self, record_id: int) -> bool:
        """Delete a work hours record"""
        self.client.table("work_hours")\
            .delete()\
            .eq("id", record_id)\
            .execute()
        return True

    def get_work_hours_summary_by_client(self) -> List[Dict]:
        """Get total work hours summarized by client"""
        # Get all work hours and aggregate in Python
        # (Supabase doesn't support GROUP BY directly via client)
        result = self.client.table("work_hours")\
            .select("*")\
            .execute()

        if not result.data:
            return []

        # Aggregate by client_number
        summary = {}
        for row in result.data:
            client_number = row['client_number']
            if client_number not in summary:
                summary[client_number] = {
                    'client_name': row['client_name'],
                    'client_number': client_number,
                    'total_hours': 0,
                    'total_minutes': 0,
                    'record_count': 0
                }
            summary[client_number]['total_hours'] += row.get('hours', 0) or 0
            summary[client_number]['total_minutes'] += row.get('minutes', 0) or 0
            summary[client_number]['record_count'] += 1

        # Sort by client_name
        records = sorted(summary.values(), key=lambda x: x['client_name'])
        return records

    # ============ TO DO Methods ============

    def add_todo(self, created_datetime: str, task_description: str,
                 due_datetime: Optional[str] = None,
                 assign_to_employee: str = 'לא',
                 employee_name: Optional[str] = None,
                 needs_reminder: str = 'לא',
                 reminder_datetime: Optional[str] = None,
                 status: str = 'פתוח') -> int:
        """Add a new todo record"""
        data = {
            "created_datetime": created_datetime,
            "task_description": task_description,
            "due_datetime": due_datetime,
            "assign_to_employee": assign_to_employee,
            "employee_name": employee_name,
            "needs_reminder": needs_reminder,
            "reminder_datetime": reminder_datetime,
            "status": status,
            "reminder_shown": 'לא',
            "overdue_shown": 'לא'
        }
        result = self.client.table("todos").insert(data).execute()
        return result.data[0]['id'] if result.data else 0

    def get_all_todos(self) -> List[Dict]:
        """Retrieve all todo records"""
        result = self.client.table("todos")\
            .select("*")\
            .order("created_datetime", desc=True)\
            .execute()
        return result.data or []

    def get_todo_by_id(self, todo_id: int) -> Optional[Dict]:
        """Retrieve a single todo record by ID"""
        result = self.client.table("todos")\
            .select("*")\
            .eq("id", todo_id)\
            .execute()
        return result.data[0] if result.data else None

    def update_todo(self, todo_id: int, created_datetime: str, task_description: str,
                    due_datetime: Optional[str] = None,
                    assign_to_employee: str = 'לא',
                    employee_name: Optional[str] = None,
                    needs_reminder: str = 'לא',
                    reminder_datetime: Optional[str] = None,
                    status: str = 'פתוח') -> bool:
        """Update an existing todo record"""
        data = {
            "created_datetime": created_datetime,
            "task_description": task_description,
            "due_datetime": due_datetime,
            "assign_to_employee": assign_to_employee,
            "employee_name": employee_name,
            "needs_reminder": needs_reminder,
            "reminder_datetime": reminder_datetime,
            "status": status,
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("todos")\
            .update(data)\
            .eq("id", todo_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def delete_todo(self, todo_id: int) -> bool:
        """Delete a todo record"""
        self.client.table("todos")\
            .delete()\
            .eq("id", todo_id)\
            .execute()
        return True

    def get_pending_reminders(self) -> List[Dict]:
        """Get todos that need reminder notification (reminder time passed, not shown yet, still open)"""
        now = datetime.now().strftime('%Y-%m-%d %H:%M')

        result = self.client.table("todos")\
            .select("*")\
            .eq("status", "פתוח")\
            .eq("needs_reminder", "כן")\
            .eq("reminder_shown", "לא")\
            .not_.is_("reminder_datetime", "null")\
            .lte("reminder_datetime", now)\
            .order("reminder_datetime")\
            .execute()
        return result.data or []

    def get_overdue_tasks(self) -> List[Dict]:
        """Get todos that are overdue (due time passed, not shown yet, still open)"""
        now = datetime.now().strftime('%Y-%m-%d %H:%M')

        result = self.client.table("todos")\
            .select("*")\
            .eq("status", "פתוח")\
            .eq("overdue_shown", "לא")\
            .not_.is_("due_datetime", "null")\
            .lt("due_datetime", now)\
            .order("due_datetime")\
            .execute()
        return result.data or []

    def mark_reminder_shown(self, todo_id: int) -> bool:
        """Mark that reminder notification has been shown"""
        data = {
            "reminder_shown": "כן",
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("todos")\
            .update(data)\
            .eq("id", todo_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    def mark_overdue_shown(self, todo_id: int) -> bool:
        """Mark that overdue notification has been shown"""
        data = {
            "overdue_shown": "כן",
            "updated_at": datetime.now().isoformat()
        }
        result = self.client.table("todos")\
            .update(data)\
            .eq("id", todo_id)\
            .execute()
        return len(result.data) > 0 if result.data else False

    # ============ Dashboard Aggregation Methods ============

    def get_billing_summary(self) -> Dict:
        """Get billing summary: total, clients only, friends only"""
        result = self.client.table("billings").select("amount, friend_name").execute()

        total = 0.0
        clients_total = 0.0
        friends_total = 0.0

        for row in (result.data or []):
            amount = row.get('amount') or 0.0
            total += amount
            if row.get('friend_name'):
                friends_total += amount
            else:
                clients_total += amount

        return {
            'total': total,
            'clients_total': clients_total,
            'friends_total': friends_total
        }

    def get_billing_by_client(self, friends_only: bool = False) -> List[Dict]:
        """Get billing amounts grouped by client"""
        result = self.client.table("billings").select("client_name, amount, friend_name").execute()

        summary = {}
        for row in (result.data or []):
            has_friend = bool(row.get('friend_name'))

            # Filter based on friends_only parameter
            if friends_only and not has_friend:
                continue
            if not friends_only and has_friend:
                continue

            client = row.get('client_name', '')
            amount = row.get('amount') or 0.0

            if client not in summary:
                summary[client] = 0.0
            summary[client] += amount

        # Convert to list and sort by amount descending
        records = [{'client_name': k, 'total': v} for k, v in summary.items()]
        records.sort(key=lambda x: x['total'], reverse=True)
        return records

    def get_current_month_billing_summary(self) -> Dict:
        """Get billing summary for current month"""
        current_month = datetime.now().strftime('%Y-%m')

        result = self.client.table("billings")\
            .select("amount, friend_name, date")\
            .ilike("date", f"{current_month}%")\
            .execute()

        total = 0.0
        clients_total = 0.0
        friends_total = 0.0

        for row in (result.data or []):
            amount = row.get('amount') or 0.0
            total += amount
            if row.get('friend_name'):
                friends_total += amount
            else:
                clients_total += amount

        return {
            'total': total,
            'clients_total': clients_total,
            'friends_total': friends_total,
            'month': current_month
        }

    def get_current_month_billing_by_client(self, friends_only: bool = False) -> List[Dict]:
        """Get current month billing amounts grouped by client"""
        current_month = datetime.now().strftime('%Y-%m')

        result = self.client.table("billings")\
            .select("client_name, amount, friend_name")\
            .ilike("date", f"{current_month}%")\
            .execute()

        summary = {}
        for row in (result.data or []):
            has_friend = bool(row.get('friend_name'))

            if friends_only and not has_friend:
                continue
            if not friends_only and has_friend:
                continue

            client = row.get('client_name', '')
            amount = row.get('amount') or 0.0

            if client not in summary:
                summary[client] = 0.0
            summary[client] += amount

        records = [{'client_name': k, 'total': v} for k, v in summary.items()]
        records.sort(key=lambda x: x['total'], reverse=True)
        return records

    def get_audit_status_counts(self) -> Dict:
        """Get audit tracking status counts for dashboard"""
        result = self.client.table("audit_tracking")\
            .select("material_received_date, draft_sent_date, report_signed_date")\
            .execute()

        total = len(result.data) if result.data else 0

        material_received = 0
        draft_sent = 0
        report_signed = 0

        for row in (result.data or []):
            if row.get('material_received_date'):
                material_received += 1
            if row.get('draft_sent_date'):
                draft_sent += 1
            if row.get('report_signed_date'):
                report_signed += 1

        return {
            'total': total,
            'material_received': material_received,
            'material_not_received': total - material_received,
            'draft_sent': draft_sent,
            'draft_not_sent': total - draft_sent,
            'report_signed': report_signed,
            'report_not_signed': total - report_signed
        }

    def get_tax_status_counts(self) -> Dict:
        """Get tax tracking status counts for dashboard"""
        result = self.client.table("tax_tracking")\
            .select("received_from_employee, keren, sent_for_client_signature_date, sent_to_sigal")\
            .execute()

        total = len(result.data) if result.data else 0

        received_yes = 0
        keren_yes = 0
        sent_signature = 0
        sent_sigal = 0

        for row in (result.data or []):
            if row.get('received_from_employee') == 'כן':
                received_yes += 1
            if row.get('keren') == 'כן':
                keren_yes += 1
            if row.get('sent_for_client_signature_date'):
                sent_signature += 1
            if row.get('sent_to_sigal') == 'כן':
                sent_sigal += 1

        return {
            'total': total,
            'received_from_employee_yes': received_yes,
            'received_from_employee_no': total - received_yes,
            'keren_yes': keren_yes,
            'keren_no': total - keren_yes,
            'sent_for_signature_yes': sent_signature,
            'sent_for_signature_no': total - sent_signature,
            'sent_to_sigal_yes': sent_sigal,
            'sent_to_sigal_no': total - sent_sigal
        }
