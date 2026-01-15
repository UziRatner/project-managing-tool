#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Weekly Audit Report Generator
Generates Excel report of clients who received material more than 7 days ago
but haven't received a draft yet.

This script should be scheduled to run every Sunday at 8:00 AM using Windows Task Scheduler.
"""

import os
import sys
from datetime import datetime, timedelta
from database import BillingDatabase
import pandas as pd

# Set the working directory to the script's directory
os.chdir(os.path.dirname(os.path.abspath(__file__)))


def generate_weekly_report():
    """Generate Excel report of delayed audits"""

    db = BillingDatabase()

    # Get all audit records
    audit_records = db.get_all_audit_tracking()

    # Get clients info for category lookup
    all_clients = db.get_all_clients()
    client_lookup = {c['client_number']: c for c in all_clients}

    # Find delayed records (7+ days since material received, no draft sent)
    delayed_records = []
    today = datetime.now()

    for record in audit_records:
        material_date_raw = record.get('material_received_date')
        draft_date_raw = record.get('draft_sent_date')

        # Only include if material received but no draft sent
        if material_date_raw and not draft_date_raw:
            try:
                material_date = datetime.strptime(material_date_raw, '%Y-%m-%d')
                days_passed = (today - material_date).days

                if days_passed >= 7:
                    # Get category from clients
                    client_info = client_lookup.get(record['client_number'], {})
                    category = client_info.get('category', '')

                    delayed_records.append({
                        'קטגוריה': category,
                        'שם לקוח': record['client_name'],
                        'מספר תיק': record['client_number'],
                        'תאריך קבלת חומר': datetime.strptime(material_date_raw, '%Y-%m-%d').strftime('%d/%m/%Y'),
                        'ימים שעברו': days_passed,
                        'הערות': record.get('notes') or ''
                    })
            except Exception as e:
                print(f"Error processing record {record['client_name']}: {e}")
                continue

    if not delayed_records:
        print("אין לקוחות עם איחור בשליחת טיוטה")
        return None

    # Sort by days passed (most delayed first)
    delayed_records.sort(key=lambda x: x['ימים שעברו'], reverse=True)

    # Create DataFrame
    df = pd.DataFrame(delayed_records)

    # Generate filename with date
    report_date = today.strftime('%Y%m%d')
    reports_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'reports')

    # Create reports directory if it doesn't exist
    if not os.path.exists(reports_dir):
        os.makedirs(reports_dir)

    filename = os.path.join(reports_dir, f'דוח_איחורי_טיוטה_{report_date}.xlsx')

    # Export to Excel
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='איחורי טיוטה')

        workbook = writer.book
        worksheet = writer.sheets['איחורי טיוטה']

        # Adjust column widths
        column_widths = {
            'A': 20,  # קטגוריה
            'B': 35,  # שם לקוח
            'C': 12,  # מספר תיק
            'D': 18,  # תאריך קבלת חומר
            'E': 12,  # ימים שעברו
            'F': 30   # הערות
        }

        for col, width in column_widths.items():
            worksheet.column_dimensions[col].width = width

        # Set RTL direction
        worksheet.sheet_view.rightToLeft = True

    print(f"דוח נוצר בהצלחה: {filename}")
    print(f"נמצאו {len(delayed_records)} לקוחות עם איחור בשליחת טיוטה")

    return filename


if __name__ == "__main__":
    try:
        result = generate_weekly_report()
        if result:
            print(f"\nהדוח נשמר ב: {result}")
    except Exception as e:
        print(f"שגיאה ביצירת הדוח: {e}")
        sys.exit(1)
