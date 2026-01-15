#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Advanced Professional GUI for Client Billing Management System
With Excel Export, Filtering, Monthly Reports, and More
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkcalendar import DateEntry
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta
from database import BillingDatabase
import pandas as pd
from typing import Optional, Dict, List
import calendar
import threading
import time

# Matplotlib for dashboard charts
import matplotlib
matplotlib.use('TkAgg')
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
plt.rcParams['font.family'] = 'Segoe UI'
plt.rcParams['axes.unicode_minus'] = False

# Hebrew text fix for matplotlib (RTL support)
try:
    from bidi.algorithm import get_display
    import arabic_reshaper
    def fix_hebrew(text):
        """Fix Hebrew text for matplotlib display"""
        if not text:
            return text
        try:
            reshaped = arabic_reshaper.reshape(text)
            return get_display(reshaped)
        except:
            return get_display(text)
except ImportError:
    def fix_hebrew(text):
        """Fallback: reverse Hebrew text manually"""
        if not text:
            return text
        # Simple reverse for Hebrew characters
        return text[::-1] if any('\u0590' <= c <= '\u05FF' for c in text) else text


class AdvancedBillingApp:
    """Advanced billing management application with reporting"""

    def __init__(self, root):
        self.root = root
        self.root.title("מערכת ניהול")
        self.root.geometry("1200x800")
        self.root.configure(bg="#f0f0f0")

        # Initialize database
        self.db = BillingDatabase()

        # Track selected record for editing
        self.selected_record_id = None

        # Configure style
        self.setup_styles()

        # Create header
        self.create_header()

        # Create notebook (tabs)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # Dashboard colors
        self.dashboard_colors = {
            'background': '#f0f0f0',
            'card_bg': '#ffffff',
            'header': '#2c3e50',
            'primary': '#3498db',
            'success': '#27ae60',
            'warning': '#f39c12',
            'danger': '#e74c3c',
            'info': '#9b59b6',
            'pie_colors': ['#3498db', '#e74c3c', '#27ae60', '#f39c12', '#9b59b6', '#1abc9c']
        }

        # Store dashboard canvas references for refresh
        self.dashboard_canvases = []

        # Create tabs - Dashboard first!
        self.create_dashboard_tab()
        self.create_data_entry_tab()
        self.create_all_records_tab()
        self.create_current_month_tab()
        self.create_historical_tab()
        self.create_reports_tab()
        self.create_friends_report_tab()
        self.create_clients_tab()
        self.create_audit_tracking_tab()
        self.create_active_audit_tab()
        self.create_tax_tracking_tab()
        self.create_work_hours_tab()
        self.create_todo_tab()

        # Start reminder notification thread
        self.reminder_thread_running = True
        self.reminder_thread = threading.Thread(target=self.check_reminders_loop, daemon=True)
        self.reminder_thread.start()

        # Handle window close event
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def setup_styles(self):
        """Configure ttk styles"""
        style = ttk.Style()
        style.theme_use('clam')

        style.configure('Header.TLabel',
                       font=('Segoe UI', 20, 'bold'),
                       background='#2c3e50',
                       foreground='white',
                       padding=15)

        style.configure('Title.TLabel',
                       font=('Segoe UI', 12, 'bold'),
                       background='#f0f0f0',
                       foreground='#2c3e50')

        style.configure('Field.TLabel',
                       font=('Segoe UI', 10),
                       background='white',
                       foreground='#34495e')

        style.configure('TNotebook', background='#f0f0f0')
        style.configure('TNotebook.Tab', font=('Segoe UI', 10, 'bold'), padding=[20, 10])

    def create_header(self):
        """Create application header"""
        header_frame = tk.Frame(self.root, bg='#2c3e50')
        header_frame.pack(fill=tk.X, pady=(0, 10))

        header_label = ttk.Label(header_frame,
                                text="מערכת ניהול",
                                style='Header.TLabel')
        header_label.pack()

    def create_data_entry_tab(self):
        """Create data entry and management tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="הזנת נתונים")

        # Create scrollable container
        canvas = tk.Canvas(tab, bg='white')
        scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # Form container
        form_frame = tk.LabelFrame(scrollable_frame,
                                  text="טופס חיוב",
                                  font=('Segoe UI', 12, 'bold'),
                                  bg='white',
                                  fg='#2c3e50',
                                  relief=tk.RIDGE,
                                  borderwidth=2,
                                  padx=20,
                                  pady=15)
        form_frame.pack(fill=tk.BOTH, padx=20, pady=20)

        self.fields = {}

        # Date field
        self.create_field(form_frame, 0, "תאריך:", "date")

        # Client name field with autocomplete
        ttk.Label(form_frame, text="שם לקוח:", style='Field.TLabel').grid(
            row=1, column=0, sticky=tk.E, padx=(0, 10), pady=10)

        self.client_name_var = tk.StringVar()
        self.client_name_entry = ttk.Entry(form_frame, textvariable=self.client_name_var,
                                           width=30, font=('Segoe UI', 10))
        self.client_name_entry.grid(row=1, column=1, sticky=tk.W, pady=10)
        self.client_name_entry.bind('<KeyRelease>', self.on_client_name_keyrelease)
        self.client_name_entry.bind('<FocusOut>', self.on_client_name_focus_out)
        self.fields["client_name"] = self.client_name_entry

        # Autocomplete (hidden initially)
        self.autocomplete_listbox = None
        self.autocomplete_window = None
        self.autocomplete_matches = []

        # Client number field with auto-fill
        ttk.Label(form_frame, text="מספר לקוח/תיק:", style='Field.TLabel').grid(
            row=2, column=0, sticky=tk.E, padx=(0, 10), pady=10)

        self.client_number_var = tk.StringVar()
        self.client_number_entry = ttk.Entry(form_frame, textvariable=self.client_number_var,
                                             width=30, font=('Segoe UI', 10))
        self.client_number_entry.grid(row=2, column=1, sticky=tk.W, pady=10)
        self.client_number_entry.bind('<KeyRelease>', self.on_client_number_keyrelease)
        self.fields["client_number"] = self.client_number_entry

        # Work type dropdown
        ttk.Label(form_frame, text="סוג העבודה:", style='Field.TLabel').grid(
            row=3, column=0, sticky=tk.E, padx=(0, 10), pady=10)

        self.work_type_var = tk.StringVar()
        self.work_type_combo = ttk.Combobox(form_frame,
                                           textvariable=self.work_type_var,
                                           values=["חיוב לחברים", "חיוב ללקוח"],
                                           state='readonly',
                                           width=30,
                                           font=('Segoe UI', 10))
        self.work_type_combo.grid(row=3, column=1, sticky=tk.W, pady=10)
        self.work_type_combo.bind('<<ComboboxSelected>>', self.on_work_type_change)

        # Dynamic field container
        self.dynamic_frame = ttk.Frame(form_frame)
        self.dynamic_frame.grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=10)

        # Amount field
        self.create_field(form_frame, 5, "סכום (₪):", "amount")

        # Notes field
        ttk.Label(form_frame, text="הערות:", style='Field.TLabel').grid(
            row=6, column=0, sticky=tk.NE, padx=(0, 10), pady=10)

        self.notes_text = tk.Text(form_frame,
                                 height=3,
                                 width=32,
                                 font=('Segoe UI', 10),
                                 relief=tk.SOLID,
                                 borderwidth=1)
        self.notes_text.grid(row=6, column=1, sticky=tk.W, pady=10)

        # Buttons
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=7, column=0, columnspan=2, pady=20)

        self.save_btn = tk.Button(button_frame,
                                  text="💾 שמור חיוב",
                                  command=self.save_billing,
                                  font=('Segoe UI', 11, 'bold'),
                                  bg='#27ae60',
                                  fg='white',
                                  activebackground='#229954',
                                  relief=tk.RAISED,
                                  borderwidth=2,
                                  padx=20,
                                  pady=10,
                                  cursor='hand2')
        self.save_btn.pack(side=tk.RIGHT, padx=5)

        self.update_btn = tk.Button(button_frame,
                                    text="✏️ עדכן רשומה",
                                    command=self.update_billing,
                                    font=('Segoe UI', 11, 'bold'),
                                    bg='#3498db',
                                    fg='white',
                                    activebackground='#2980b9',
                                    relief=tk.RAISED,
                                    borderwidth=2,
                                    padx=20,
                                    pady=10,
                                    cursor='hand2',
                                    state='disabled')
        self.update_btn.pack(side=tk.RIGHT, padx=5)

        clear_btn = tk.Button(button_frame,
                            text="🗑️ נקה טופס",
                            command=self.clear_form,
                            font=('Segoe UI', 11, 'bold'),
                            bg='#e74c3c',
                            fg='white',
                            activebackground='#c0392b',
                            relief=tk.RAISED,
                            borderwidth=2,
                            padx=20,
                            pady=10,
                            cursor='hand2')
        clear_btn.pack(side=tk.RIGHT, padx=5)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def create_all_records_tab(self):
        """Create tab for all records with filtering"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="כל הרשומות")

        # Filter section
        filter_frame = tk.LabelFrame(tab,
                                    text="סינון וחיפוש",
                                    font=('Segoe UI', 11, 'bold'),
                                    bg='white',
                                    fg='#2c3e50',
                                    padx=15,
                                    pady=10)
        filter_frame.pack(fill=tk.X, padx=10, pady=10)

        # Filter fields
        self.filter_vars = {}
        self.filter_entries = {}  # Store entry widgets for autocomplete

        row = 0
        col = 0
        filters = [
            ("שם לקוח:", "client_name"),
            ("מספר לקוח:", "client_number"),
            ("סוג עבודה:", "work_type"),
            ("שם חבר:", "friend_name")
        ]

        for label_text, field_name in filters:
            ttk.Label(filter_frame, text=label_text, font=('Segoe UI', 9, 'bold')).grid(
                row=row, column=col*2, sticky=tk.E, padx=5, pady=5)

            var = tk.StringVar()
            entry = ttk.Entry(filter_frame, textvariable=var, width=20, font=('Segoe UI', 9))
            entry.grid(row=row, column=col*2+1, sticky=tk.W, padx=5, pady=5)

            # Special handling for client_name filter - add autocomplete
            if field_name == "client_name":
                entry.bind('<KeyRelease>', self.on_filter_client_name_keyrelease)
                entry.bind('<FocusOut>', self.on_filter_client_name_focus_out)
                self.filter_entries['client_name'] = entry
            else:
                entry.bind('<KeyRelease>', lambda e: self.apply_filters())

            if field_name == "client_number":
                self.filter_entries['client_number'] = entry

            self.filter_vars[field_name] = var

            col += 1
            if col >= 2:
                col = 0
                row += 1

        # Autocomplete listbox for filter (initially hidden)
        self.filter_autocomplete_listbox = None

        # Buttons
        btn_frame = ttk.Frame(filter_frame)
        btn_frame.grid(row=row+1, column=0, columnspan=4, pady=10)

        tk.Button(btn_frame,
                 text="🔍 חפש",
                 command=self.apply_filters,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#3498db',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame,
                 text="🔄 נקה סינון",
                 command=self.clear_filters,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#95a5a6',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame,
                 text="📊 ייצא לאקסל",
                 command=self.export_to_excel,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#27ae60',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=5)

        # Records table
        table_frame = ttk.Frame(tab)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # Scrollbars
        tree_scroll_y = ttk.Scrollbar(table_frame)
        tree_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        tree_scroll_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL)
        tree_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.all_records_tree = ttk.Treeview(table_frame,
                                            yscrollcommand=tree_scroll_y.set,
                                            xscrollcommand=tree_scroll_x.set,
                                            selectmode='browse',
                                            height=15)
        self.all_records_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tree_scroll_y.config(command=self.all_records_tree.yview)
        tree_scroll_x.config(command=self.all_records_tree.xview)

        # Define columns
        self.all_records_tree['columns'] = ('date', 'client', 'number', 'type',
                                           'friend', 'work_desc', 'amount', 'notes')

        # Format columns
        self.all_records_tree.column('#0', width=50, minwidth=50, anchor=tk.CENTER)
        self.all_records_tree.column('date', width=100, minwidth=80, anchor=tk.CENTER)
        self.all_records_tree.column('client', width=150, minwidth=100, anchor=tk.CENTER)
        self.all_records_tree.column('number', width=100, minwidth=80, anchor=tk.CENTER)
        self.all_records_tree.column('type', width=120, minwidth=100, anchor=tk.CENTER)
        self.all_records_tree.column('friend', width=120, minwidth=100, anchor=tk.CENTER)
        self.all_records_tree.column('work_desc', width=150, minwidth=100, anchor=tk.CENTER)
        self.all_records_tree.column('amount', width=100, minwidth=80, anchor=tk.CENTER)
        self.all_records_tree.column('notes', width=200, minwidth=150, anchor=tk.CENTER)

        # Create headings
        self.all_records_tree.heading('#0', text='ID', anchor=tk.CENTER)
        self.all_records_tree.heading('date', text='תאריך', anchor=tk.CENTER)
        self.all_records_tree.heading('client', text='שם לקוח', anchor=tk.CENTER)
        self.all_records_tree.heading('number', text='מספר לקוח', anchor=tk.CENTER)
        self.all_records_tree.heading('type', text='סוג', anchor=tk.CENTER)
        self.all_records_tree.heading('friend', text='שם חבר', anchor=tk.CENTER)
        self.all_records_tree.heading('work_desc', text='תיאור עבודה', anchor=tk.CENTER)
        self.all_records_tree.heading('amount', text='סכום (₪)', anchor=tk.CENTER)
        self.all_records_tree.heading('notes', text='הערות', anchor=tk.CENTER)

        # Bind selection event - auto-fill filter fields when row is selected
        self.all_records_tree.bind('<<TreeviewSelect>>', self.on_record_select)

        # Action buttons
        action_frame = ttk.Frame(tab)
        action_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        tk.Button(action_frame,
                 text="✏️ ערוך",
                 command=self.edit_selected_record,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#3498db',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(action_frame,
                 text="🗑️ מחק",
                 command=self.delete_selected_record,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#e74c3c',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=5)

        # Summary frame at bottom
        self.all_records_summary_frame = tk.Frame(tab, bg='#2c3e50', padx=10, pady=8)
        self.all_records_summary_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        self.all_records_summary_label = tk.Label(self.all_records_summary_frame,
                                                  text="",
                                                  font=('Segoe UI', 11, 'bold'),
                                                  bg='#2c3e50',
                                                  fg='white')
        self.all_records_summary_label.pack()

        # Load all records
        self.load_all_records()

    def create_current_month_tab(self):
        """Create tab for current month billings"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="חודש נוכחי")

        # Info frame
        info_frame = tk.LabelFrame(tab,
                                  text="חיובי החודש הנוכחי",
                                  font=('Segoe UI', 12, 'bold'),
                                  bg='white',
                                  fg='#2c3e50',
                                  padx=15,
                                  pady=10)
        info_frame.pack(fill=tk.X, padx=10, pady=10)

        current_month = datetime.now().strftime('%m/%Y')
        ttk.Label(info_frame,
                 text=f"חודש: {current_month}",
                 font=('Segoe UI', 11, 'bold')).pack()

        # Summary labels
        self.current_month_summary_frame = ttk.Frame(info_frame)
        self.current_month_summary_frame.pack(fill=tk.X, pady=10)

        # Sort options frame
        sort_frame = tk.LabelFrame(tab,
                                  text="מיון",
                                  font=('Segoe UI', 11, 'bold'),
                                  bg='white',
                                  fg='#2c3e50',
                                  padx=15,
                                  pady=10)
        sort_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        # Primary sort
        ttk.Label(sort_frame, text="מיון ראשי:", font=('Segoe UI', 10, 'bold')).grid(
            row=0, column=0, padx=5, pady=5, sticky=tk.E)

        self.current_month_sort_primary = tk.StringVar(value="client")
        primary_options = [
            ("לקוח", "client"),
            ("תאריך", "date"),
            ("מספר לקוח", "number"),
            ("סוג עבודה", "type"),
            ("סכום", "amount")
        ]

        col = 1
        for label, value in primary_options:
            ttk.Radiobutton(sort_frame,
                          text=label,
                          variable=self.current_month_sort_primary,
                          value=value,
                          command=self.load_current_month).grid(
                row=0, column=col, padx=5, pady=5)
            col += 1

        # Secondary sort
        ttk.Label(sort_frame, text="מיון משני:", font=('Segoe UI', 10, 'bold')).grid(
            row=1, column=0, padx=5, pady=5, sticky=tk.E)

        self.current_month_sort_secondary = tk.StringVar(value="type")
        secondary_options = [
            ("סוג עבודה", "type"),
            ("תאריך", "date"),
            ("סכום", "amount"),
            ("שם חבר", "friend"),
            ("ללא", "none")
        ]

        col = 1
        for label, value in secondary_options:
            ttk.Radiobutton(sort_frame,
                          text=label,
                          variable=self.current_month_sort_secondary,
                          value=value,
                          command=self.load_current_month).grid(
                row=1, column=col, padx=5, pady=5)
            col += 1

        # Table
        table_frame = ttk.Frame(tab)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        tree_scroll = ttk.Scrollbar(table_frame)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.current_month_tree = ttk.Treeview(table_frame,
                                              yscrollcommand=tree_scroll.set,
                                              selectmode='browse',
                                              height=20)
        self.current_month_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.config(command=self.current_month_tree.yview)

        # Configure columns
        self.current_month_tree['columns'] = ('date', 'client', 'number', 'type',
                                             'friend', 'work_desc', 'amount')

        self.current_month_tree.column('#0', width=50, minwidth=50)
        self.current_month_tree.column('date', width=100, minwidth=80)
        self.current_month_tree.column('client', width=150, minwidth=100)
        self.current_month_tree.column('number', width=100, minwidth=80)
        self.current_month_tree.column('type', width=120, minwidth=100)
        self.current_month_tree.column('friend', width=120, minwidth=100)
        self.current_month_tree.column('work_desc', width=150, minwidth=100)
        self.current_month_tree.column('amount', width=100, minwidth=80)

        self.current_month_tree.heading('#0', text='ID')
        self.current_month_tree.heading('date', text='תאריך')
        self.current_month_tree.heading('client', text='שם לקוח')
        self.current_month_tree.heading('number', text='מספר לקוח')
        self.current_month_tree.heading('type', text='סוג')
        self.current_month_tree.heading('friend', text='שם חבר')
        self.current_month_tree.heading('work_desc', text='תיאור עבודה')
        self.current_month_tree.heading('amount', text='סכום (₪)')

        # Refresh button
        tk.Button(tab,
                 text="🔄 רענן",
                 command=self.load_current_month,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#3498db',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(pady=10)

        self.load_current_month()

    def create_historical_tab(self):
        """Create tab for historical data with date range"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="חודשים קודמים")

        # Date range selector
        selector_frame = tk.LabelFrame(tab,
                                      text="בחר טווח תאריכים",
                                      font=('Segoe UI', 11, 'bold'),
                                      bg='white',
                                      fg='#2c3e50',
                                      padx=15,
                                      pady=10)
        selector_frame.pack(fill=tk.X, padx=10, pady=10)

        ttk.Label(selector_frame, text="מתאריך:", font=('Segoe UI', 10, 'bold')).grid(
            row=0, column=0, padx=5, pady=5)

        self.hist_start_date = DateEntry(selector_frame,
                                         width=15,
                                         background='#3498db',
                                         foreground='white',
                                         font=('Segoe UI', 10),
                                         date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.hist_start_date.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(selector_frame, text="עד תאריך:", font=('Segoe UI', 10, 'bold')).grid(
            row=0, column=2, padx=5, pady=5)

        self.hist_end_date = DateEntry(selector_frame,
                                       width=15,
                                       background='#3498db',
                                       foreground='white',
                                       font=('Segoe UI', 10),
                                       date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.hist_end_date.grid(row=0, column=3, padx=5, pady=5)

        tk.Button(selector_frame,
                 text="🔍 הצג",
                 command=self.load_historical_data,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#3498db',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').grid(row=0, column=4, padx=10, pady=5)

        # Quick month selector
        quick_frame = ttk.Frame(selector_frame)
        quick_frame.grid(row=1, column=0, columnspan=5, pady=10)

        ttk.Label(quick_frame, text="בחירה מהירה:", font=('Segoe UI', 9, 'bold')).pack(
            side=tk.LEFT, padx=5)

        for i in range(1, 7):
            month_date = datetime.now() - relativedelta(months=i)
            month_name = month_date.strftime('%m/%Y')

            tk.Button(quick_frame,
                     text=month_name,
                     command=lambda m=month_date: self.select_specific_month(m),
                     font=('Segoe UI', 9),
                     bg='#ecf0f1',
                     relief=tk.RAISED,
                     padx=10,
                     pady=3,
                     cursor='hand2').pack(side=tk.LEFT, padx=2)

        # Summary frame
        self.hist_summary_frame = ttk.Frame(tab)
        self.hist_summary_frame.pack(fill=tk.X, padx=10, pady=5)

        # Sort options frame for historical
        hist_sort_frame = tk.LabelFrame(tab,
                                        text="מיון",
                                        font=('Segoe UI', 10, 'bold'),
                                        bg='white',
                                        fg='#2c3e50',
                                        padx=10,
                                        pady=5)
        hist_sort_frame.pack(fill=tk.X, padx=10, pady=5)

        # Primary sort
        ttk.Label(hist_sort_frame, text="מיון ראשי:", font=('Segoe UI', 9, 'bold')).grid(
            row=0, column=0, padx=3, pady=3, sticky=tk.E)

        self.hist_sort_primary = tk.StringVar(value="client")
        hist_primary_options = [
            ("לקוח", "client"),
            ("תאריך", "date"),
            ("מספר לקוח", "number"),
            ("סוג עבודה", "type")
        ]

        col = 1
        for label, value in hist_primary_options:
            ttk.Radiobutton(hist_sort_frame,
                          text=label,
                          variable=self.hist_sort_primary,
                          value=value,
                          command=self.load_historical_data).grid(
                row=0, column=col, padx=3, pady=3)
            col += 1

        # Secondary sort
        ttk.Label(hist_sort_frame, text="מיון משני:", font=('Segoe UI', 9, 'bold')).grid(
            row=0, column=col, padx=3, pady=3, sticky=tk.E)
        col += 1

        self.hist_sort_secondary = tk.StringVar(value="type")
        hist_secondary_options = [
            ("סוג עבודה", "type"),
            ("תאריך", "date"),
            ("ללא", "none")
        ]

        for label, value in hist_secondary_options:
            ttk.Radiobutton(hist_sort_frame,
                          text=label,
                          variable=self.hist_sort_secondary,
                          value=value,
                          command=self.load_historical_data).grid(
                row=0, column=col, padx=3, pady=3)
            col += 1

        # Table
        table_frame = ttk.Frame(tab)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        tree_scroll = ttk.Scrollbar(table_frame)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.hist_tree = ttk.Treeview(table_frame,
                                     yscrollcommand=tree_scroll.set,
                                     selectmode='browse',
                                     height=18)
        self.hist_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.config(command=self.hist_tree.yview)

        # Configure columns
        self.hist_tree['columns'] = ('date', 'client', 'number', 'type',
                                     'friend', 'work_desc', 'amount')

        self.hist_tree.column('#0', width=50)
        self.hist_tree.column('date', width=100)
        self.hist_tree.column('client', width=150)
        self.hist_tree.column('number', width=100)
        self.hist_tree.column('type', width=120)
        self.hist_tree.column('friend', width=120)
        self.hist_tree.column('work_desc', width=150)
        self.hist_tree.column('amount', width=100)

        self.hist_tree.heading('#0', text='ID')
        self.hist_tree.heading('date', text='תאריך')
        self.hist_tree.heading('client', text='שם לקוח')
        self.hist_tree.heading('number', text='מספר לקוח')
        self.hist_tree.heading('type', text='סוג')
        self.hist_tree.heading('friend', text='שם חבר')
        self.hist_tree.heading('work_desc', text='תיאור עבודה')
        self.hist_tree.heading('amount', text='סכום (₪)')

    def create_reports_tab(self):
        """Create tab for cumulative reports and summaries"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="דוחות וריכוזים")

        # Report options
        options_frame = tk.LabelFrame(tab,
                                     text="אפשרויות דוח",
                                     font=('Segoe UI', 11, 'bold'),
                                     bg='white',
                                     fg='#2c3e50',
                                     padx=15,
                                     pady=10)
        options_frame.pack(fill=tk.X, padx=10, pady=10)

        # Date range
        date_frame = ttk.Frame(options_frame)
        date_frame.pack(fill=tk.X, pady=5)

        ttk.Label(date_frame, text="טווח תאריכים:", font=('Segoe UI', 10, 'bold')).pack(
            side=tk.LEFT, padx=5)

        self.report_start_date = DateEntry(date_frame,
                                          width=12,
                                          background='#3498db',
                                          foreground='white',
                                          font=('Segoe UI', 9),
                                          date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.report_start_date.pack(side=tk.LEFT, padx=5)

        ttk.Label(date_frame, text="עד", font=('Segoe UI', 10)).pack(side=tk.LEFT, padx=5)

        self.report_end_date = DateEntry(date_frame,
                                        width=12,
                                        background='#3498db',
                                        foreground='white',
                                        font=('Segoe UI', 9),
                                        date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.report_end_date.pack(side=tk.LEFT, padx=5)

        # Primary group by options
        group_frame = ttk.Frame(options_frame)
        group_frame.pack(fill=tk.X, pady=5)

        ttk.Label(group_frame, text="מיון ראשי:", font=('Segoe UI', 10, 'bold')).pack(
            side=tk.LEFT, padx=5)

        self.group_by_var = tk.StringVar(value="client")

        ttk.Radiobutton(group_frame, text="לקוח", variable=self.group_by_var,
                       value="client").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame, text="מספר תיק", variable=self.group_by_var,
                       value="number").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame, text="לקוח + מספר תיק", variable=self.group_by_var,
                       value="client_number").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame, text="סוג עבודה", variable=self.group_by_var,
                       value="type").pack(side=tk.LEFT, padx=5)

        # Secondary group by options
        group_frame2 = ttk.Frame(options_frame)
        group_frame2.pack(fill=tk.X, pady=5)

        ttk.Label(group_frame2, text="מיון משני:", font=('Segoe UI', 10, 'bold')).pack(
            side=tk.LEFT, padx=5)

        self.group_by_secondary_var = tk.StringVar(value="type")

        ttk.Radiobutton(group_frame2, text="סוג עבודה", variable=self.group_by_secondary_var,
                       value="type").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame2, text="לקוח", variable=self.group_by_secondary_var,
                       value="client").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame2, text="מספר תיק", variable=self.group_by_secondary_var,
                       value="number").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame2, text="שם חבר", variable=self.group_by_secondary_var,
                       value="friend").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame2, text="ללא", variable=self.group_by_secondary_var,
                       value="none").pack(side=tk.LEFT, padx=5)

        # Third level grouping - details
        group_frame3 = ttk.Frame(options_frame)
        group_frame3.pack(fill=tk.X, pady=5)

        ttk.Label(group_frame3, text="פירוט:", font=('Segoe UI', 10, 'bold')).pack(
            side=tk.LEFT, padx=5)

        self.group_by_third_var = tk.StringVar(value="none")

        ttk.Radiobutton(group_frame3, text="תיאור עבודה", variable=self.group_by_third_var,
                       value="work_desc").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame3, text="שם חבר", variable=self.group_by_third_var,
                       value="friend").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(group_frame3, text="ללא", variable=self.group_by_third_var,
                       value="none").pack(side=tk.LEFT, padx=5)

        # Generate button
        tk.Button(options_frame,
                 text="📊 צור דוח",
                 command=self.generate_report,
                 font=('Segoe UI', 11, 'bold'),
                 bg='#27ae60',
                 fg='white',
                 padx=20,
                 pady=8,
                 cursor='hand2').pack(pady=10)

        # Report display
        display_frame = ttk.Frame(tab)
        display_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # Scrollbars
        report_scroll_y = ttk.Scrollbar(display_frame)
        report_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        report_scroll_x = ttk.Scrollbar(display_frame, orient=tk.HORIZONTAL)
        report_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.report_tree = ttk.Treeview(display_frame,
                                       yscrollcommand=report_scroll_y.set,
                                       xscrollcommand=report_scroll_x.set,
                                       selectmode='browse',
                                       height=18)
        self.report_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        report_scroll_y.config(command=self.report_tree.yview)
        report_scroll_x.config(command=self.report_tree.xview)

        # Export button
        tk.Button(tab,
                 text="📥 ייצא דוח לאקסל",
                 command=self.export_report_to_excel,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#27ae60',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(pady=10)

    def create_friends_report_tab(self):
        """Create tab for friends billing report"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="דוח חיובי חברים")

        # Report options
        options_frame = tk.LabelFrame(tab,
                                     text="דוח חיובי חברים לפי לקוח",
                                     font=('Segoe UI', 11, 'bold'),
                                     bg='white',
                                     fg='#2c3e50',
                                     padx=15,
                                     pady=10)
        options_frame.pack(fill=tk.X, padx=10, pady=10)

        # Date range
        date_frame = ttk.Frame(options_frame)
        date_frame.pack(fill=tk.X, pady=5)

        ttk.Label(date_frame, text="טווח תאריכים:", font=('Segoe UI', 10, 'bold')).pack(
            side=tk.LEFT, padx=5)

        self.friends_report_start_date = DateEntry(date_frame,
                                                   width=12,
                                                   background='#3498db',
                                                   foreground='white',
                                                   font=('Segoe UI', 9),
                                                   date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.friends_report_start_date.pack(side=tk.LEFT, padx=5)

        ttk.Label(date_frame, text="עד", font=('Segoe UI', 10)).pack(side=tk.LEFT, padx=5)

        self.friends_report_end_date = DateEntry(date_frame,
                                                 width=12,
                                                 background='#3498db',
                                                 foreground='white',
                                                 font=('Segoe UI', 9),
                                                 date_pattern='dd/mm/yyyy', firstweekday='sunday')
        self.friends_report_end_date.pack(side=tk.LEFT, padx=5)

        # Generate button
        tk.Button(date_frame,
                 text="📊 צור דוח",
                 command=self.generate_friends_report,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#27ae60',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=20)

        # Summary frame
        self.friends_report_summary = ttk.Frame(options_frame)
        self.friends_report_summary.pack(fill=tk.X, pady=5)

        # Report display
        display_frame = ttk.Frame(tab)
        display_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # Scrollbars
        report_scroll_y = ttk.Scrollbar(display_frame)
        report_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        report_scroll_x = ttk.Scrollbar(display_frame, orient=tk.HORIZONTAL)
        report_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.friends_report_tree = ttk.Treeview(display_frame,
                                                yscrollcommand=report_scroll_y.set,
                                                xscrollcommand=report_scroll_x.set,
                                                selectmode='browse',
                                                height=18)
        self.friends_report_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        report_scroll_y.config(command=self.friends_report_tree.yview)
        report_scroll_x.config(command=self.friends_report_tree.xview)

        # Setup columns
        self.friends_report_tree['columns'] = ('לקוח', 'מספר לקוח', 'שם חבר', 'סכום')
        self.friends_report_tree.column('#0', width=50)
        self.friends_report_tree.column('לקוח', width=180)
        self.friends_report_tree.column('מספר לקוח', width=100)
        self.friends_report_tree.column('שם חבר', width=150)
        self.friends_report_tree.column('סכום', width=120)

        self.friends_report_tree.heading('#0', text='#')
        self.friends_report_tree.heading('לקוח', text='לקוח')
        self.friends_report_tree.heading('מספר לקוח', text='מספר לקוח')
        self.friends_report_tree.heading('שם חבר', text='שם חבר')
        self.friends_report_tree.heading('סכום', text='סכום (₪)')

        # Export button
        tk.Button(tab,
                 text="📥 ייצא דוח חברים לאקסל",
                 command=self.export_friends_report_to_excel,
                 font=('Segoe UI', 10, 'bold'),
                 bg='#27ae60',
                 fg='white',
                 padx=15,
                 pady=5,
                 cursor='hand2').pack(pady=10)

    def create_field(self, parent, row, label_text, field_name):
        """Create a standard form field"""
        ttk.Label(parent, text=label_text, style='Field.TLabel').grid(
            row=row, column=0, sticky=tk.E, padx=(0, 10), pady=10)

        if field_name == "date":
            field = DateEntry(parent,
                            width=28,
                            background='#3498db',
                            foreground='white',
                            borderwidth=2,
                            font=('Segoe UI', 10),
                            date_pattern='dd/mm/yyyy',
                            locale='he_IL')
            field.set_date(datetime.now())
        else:
            field = ttk.Entry(parent, width=30, font=('Segoe UI', 10))

        field.grid(row=row, column=1, sticky=tk.W, pady=10)
        self.fields[field_name] = field

    def on_client_number_keyrelease(self, event=None):
        """Auto-fill client name when client number is entered"""
        client_number = self.client_number_var.get().strip()
        if not client_number:
            return

        # Search for client by number
        clients = self.db.get_all_clients()
        for client in clients:
            if client['client_number'] == client_number:
                # Found - update client name
                self.client_name_var.set(client['client_name'])
                break

    def on_client_name_keyrelease(self, event=None):
        """Show autocomplete suggestions for client name"""
        # Handle special keys
        if event and event.keysym in ('Up', 'Down', 'Return', 'Escape'):
            self.handle_autocomplete_keys(event)
            return

        search_text = self.client_name_var.get().strip()

        # Hide autocomplete if less than 2 characters
        if len(search_text) < 2:
            self.hide_autocomplete()
            return

        # Get matching clients
        clients = self.db.get_all_clients()
        matches = []
        for client in clients:
            if search_text in client['client_name']:
                matches.append(client)

        if not matches:
            self.hide_autocomplete()
            return

        # Show autocomplete listbox
        self.show_autocomplete(matches)

    def show_autocomplete(self, matches):
        """Display autocomplete dropdown"""
        # Remove existing listbox
        self.hide_autocomplete()

        # Create toplevel window for autocomplete
        self.autocomplete_window = tk.Toplevel(self.root)
        self.autocomplete_window.wm_overrideredirect(True)  # No window decorations
        self.autocomplete_window.attributes('-topmost', True)

        # Create listbox inside toplevel
        self.autocomplete_listbox = tk.Listbox(
            self.autocomplete_window,
            font=('Segoe UI', 10),
            height=min(len(matches), 8),
            width=45,
            bg='white',
            relief=tk.SOLID,
            borderwidth=1,
            selectmode=tk.SINGLE,
            activestyle='dotbox'
        )
        self.autocomplete_listbox.pack()

        # Add matches
        for client in matches[:8]:  # Limit to 8 results
            display_text = f"{client['client_name']} ({client['client_number']})"
            self.autocomplete_listbox.insert(tk.END, display_text)

        # Position below the entry
        x = self.client_name_entry.winfo_rootx()
        y = self.client_name_entry.winfo_rooty() + self.client_name_entry.winfo_height()
        self.autocomplete_window.geometry(f"+{x}+{y}")

        # Bind selection - single click selects
        self.autocomplete_listbox.bind('<ButtonRelease-1>', self.select_autocomplete)
        self.autocomplete_listbox.bind('<Return>', self.select_autocomplete)

        # Store matches for later use
        self.autocomplete_matches = matches[:8]

        # Select first item by default
        if matches:
            self.autocomplete_listbox.selection_set(0)

    def hide_autocomplete(self):
        """Hide autocomplete dropdown"""
        if hasattr(self, 'autocomplete_window') and self.autocomplete_window:
            self.autocomplete_window.destroy()
            self.autocomplete_window = None
        self.autocomplete_listbox = None
        self.autocomplete_matches = []

    def handle_autocomplete_keys(self, event):
        """Handle keyboard navigation in autocomplete"""
        if not self.autocomplete_listbox:
            return

        if event.keysym == 'Down':
            # Move selection down
            current = self.autocomplete_listbox.curselection()
            if current:
                next_idx = min(current[0] + 1, self.autocomplete_listbox.size() - 1)
            else:
                next_idx = 0
            self.autocomplete_listbox.selection_clear(0, tk.END)
            self.autocomplete_listbox.selection_set(next_idx)
            self.autocomplete_listbox.see(next_idx)

        elif event.keysym == 'Up':
            # Move selection up
            current = self.autocomplete_listbox.curselection()
            if current:
                prev_idx = max(current[0] - 1, 0)
            else:
                prev_idx = 0
            self.autocomplete_listbox.selection_clear(0, tk.END)
            self.autocomplete_listbox.selection_set(prev_idx)
            self.autocomplete_listbox.see(prev_idx)

        elif event.keysym == 'Return':
            self.select_autocomplete()

        elif event.keysym == 'Escape':
            self.hide_autocomplete()

    def select_autocomplete(self, event=None):
        """Select item from autocomplete"""
        if not self.autocomplete_listbox:
            return

        selection = self.autocomplete_listbox.curselection()
        if selection and hasattr(self, 'autocomplete_matches') and self.autocomplete_matches:
            idx = selection[0]
            client = self.autocomplete_matches[idx]
            # Update both fields
            self.client_name_var.set(client['client_name'])
            self.client_number_var.set(client['client_number'])

        self.hide_autocomplete()

    def on_client_name_focus_out(self, event=None):
        """When leaving client name field, try to auto-fill client number"""
        # Small delay to allow listbox click to work
        self.root.after(200, self._check_and_fill_client_number)

    def _check_and_fill_client_number(self):
        """Check if client name matches and fill number"""
        self.hide_autocomplete()

        client_name = self.client_name_var.get().strip()
        if not client_name:
            return

        # If client number is already filled, don't override
        if self.client_number_var.get().strip():
            return

        # Search for exact match
        clients = self.db.get_all_clients()
        for client in clients:
            if client['client_name'] == client_name:
                self.client_number_var.set(client['client_number'])
                break

    def on_work_type_change(self, event=None):
        """Handle work type selection change"""
        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()

        work_type = self.work_type_var.get()

        if work_type == "חיוב לחברים":
            ttk.Label(self.dynamic_frame,
                     text="שם החבר/ה:",
                     style='Field.TLabel').grid(row=0, column=0, sticky=tk.E, padx=(0, 10), pady=5)

            self.friend_name_entry = ttk.Entry(self.dynamic_frame,
                                              width=30,
                                              font=('Segoe UI', 10))
            self.friend_name_entry.grid(row=0, column=1, sticky=tk.W, pady=5)

        elif work_type == "חיוב ללקוח":
            ttk.Label(self.dynamic_frame,
                     text="סוג העבודה:",
                     style='Field.TLabel').grid(row=0, column=0, sticky=tk.E, padx=(0, 10), pady=5)

            self.work_desc_entry = ttk.Entry(self.dynamic_frame,
                                            width=30,
                                            font=('Segoe UI', 10))
            self.work_desc_entry.grid(row=0, column=1, sticky=tk.W, pady=5)

    def save_billing(self):
        """Save new billing to database"""
        try:
            # Validate and collect data
            date = self.fields['date'].get_date().strftime('%Y-%m-%d')
            client_name = self.client_name_var.get().strip()
            client_number = self.client_number_var.get().strip()
            work_type = self.work_type_var.get()

            if not client_name:
                messagebox.showerror("שגיאה", "נא להזין שם לקוח")
                return
            if not client_number:
                messagebox.showerror("שגיאה", "נא להזין מספר לקוח")
                return
            if not work_type:
                messagebox.showerror("שגיאה", "נא לבחור סוג עבודה")
                return

            friend_name = None
            work_description = None

            if work_type == "חיוב לחברים":
                friend_name = self.friend_name_entry.get().strip()
                if not friend_name:
                    messagebox.showerror("שגיאה", "נא להזין שם חבר/ה")
                    return
            elif work_type == "חיוב ללקוח":
                work_description = self.work_desc_entry.get().strip()
                if not work_description:
                    messagebox.showerror("שגיאה", "נא להזין סוג עבודה")
                    return

            amount_str = self.fields['amount'].get().strip()
            amount = float(amount_str) if amount_str else None
            notes = self.notes_text.get("1.0", tk.END).strip()

            # Save to database
            billing_id = self.db.add_billing(
                date=date,
                client_name=client_name,
                client_number=client_number,
                work_type=work_type,
                friend_name=friend_name,
                work_description=work_description,
                amount=amount,
                notes=notes if notes else None
            )

            messagebox.showinfo("הצלחה", f"החיוב נשמר בהצלחה! מספר: {billing_id}")
            self.clear_form()
            self.refresh_all_views()

        except ValueError as e:
            messagebox.showerror("שגיאה", f"שגיאה בסכום: {str(e)}")
        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בשמירת החיוב: {str(e)}")

    def update_billing(self):
        """Update existing billing record"""
        if not self.selected_record_id:
            messagebox.showerror("שגיאה", "לא נבחרה רשומה לעדכון")
            return

        try:
            date = self.fields['date'].get_date().strftime('%Y-%m-%d')
            client_name = self.client_name_var.get().strip()
            client_number = self.client_number_var.get().strip()
            work_type = self.work_type_var.get()

            if not client_name or not client_number or not work_type:
                messagebox.showerror("שגיאה", "נא למלא את כל השדות החובה")
                return

            friend_name = None
            work_description = None

            if work_type == "חיוב לחברים":
                friend_name = self.friend_name_entry.get().strip()
                if not friend_name:
                    messagebox.showerror("שגיאה", "נא להזין שם חבר/ה")
                    return
            elif work_type == "חיוב ללקוח":
                work_description = self.work_desc_entry.get().strip()
                if not work_description:
                    messagebox.showerror("שגיאה", "נא להזין סוג עבודה")
                    return

            amount_str = self.fields['amount'].get().strip()
            amount = float(amount_str) if amount_str else None
            notes = self.notes_text.get("1.0", tk.END).strip()

            # Update in database
            success = self.db.update_billing(
                self.selected_record_id,
                date=date,
                client_name=client_name,
                client_number=client_number,
                work_type=work_type,
                friend_name=friend_name,
                work_description=work_description,
                amount=amount,
                notes=notes if notes else None
            )

            if success:
                messagebox.showinfo("הצלחה", "הרשומה עודכנה בהצלחה!")
                self.clear_form()
                self.refresh_all_views()
            else:
                messagebox.showerror("שגיאה", "לא ניתן לעדכן את הרשומה")

        except ValueError as e:
            messagebox.showerror("שגיאה", f"שגיאה בסכום: {str(e)}")
        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בעדכון: {str(e)}")

    def clear_form(self):
        """Clear all form fields"""
        self.fields['date'].set_date(datetime.now())
        self.client_name_var.set('')
        self.client_number_var.set('')
        self.fields['amount'].delete(0, tk.END)
        self.work_type_var.set('')
        self.notes_text.delete("1.0", tk.END)

        # Hide autocomplete if visible
        self.hide_autocomplete()

        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()

        self.selected_record_id = None
        self.save_btn.config(state='normal')
        self.update_btn.config(state='disabled')

    def load_all_records(self, filtered_data=None):
        """Load all records into the table"""
        for item in self.all_records_tree.get_children():
            self.all_records_tree.delete(item)

        billings = filtered_data if filtered_data is not None else self.db.get_all_billings()

        # Calculate totals
        total_count = len(billings)
        total_amount = sum(b['amount'] or 0 for b in billings)

        for billing in billings:
            self.all_records_tree.insert('', tk.END,
                                        text=billing['id'],
                                        values=(
                                            billing['date'],
                                            billing['client_name'],
                                            billing['client_number'],
                                            billing['work_type'],
                                            billing.get('friend_name', '') or '',
                                            billing.get('work_description', '') or '',
                                            f"{billing['amount']:.2f}" if billing['amount'] else "",
                                            billing.get('notes', '') or ''
                                        ))

        # Update summary label
        self.all_records_summary_label.config(
            text=f"סה\"כ: {total_count} רשומות  |  סכום כולל: ₪{total_amount:,.2f}"
        )

    def apply_filters(self):
        """Apply filters to records"""
        criteria = {}
        for field, var in self.filter_vars.items():
            value = var.get().strip()
            if value:
                criteria[field] = value

        if criteria:
            filtered = self.db.search_billings(**criteria)
            self.load_all_records(filtered)
        else:
            self.load_all_records()

    def clear_filters(self):
        """Clear all filters"""
        for var in self.filter_vars.values():
            var.set('')
        self.load_all_records()

    # ============ Filter Autocomplete Methods ============

    def on_filter_client_name_keyrelease(self, event):
        """Handle key release in filter client name field - show autocomplete"""
        # Skip special keys
        if event.keysym in ('Up', 'Down', 'Return', 'Escape', 'Tab', 'Shift_L', 'Shift_R', 'Control_L', 'Control_R'):
            if event.keysym in ('Up', 'Down', 'Return', 'Escape') and self.filter_autocomplete_listbox:
                self.handle_filter_autocomplete_keys(event)
            return

        typed_text = self.filter_vars['client_name'].get().strip()

        if len(typed_text) < 2:
            self.hide_filter_autocomplete()
            self.apply_filters()
            return

        # Get matching clients
        clients = self.db.get_all_clients()
        matches = [c for c in clients if typed_text.lower() in c['client_name'].lower()][:8]

        if matches:
            self.show_filter_autocomplete(matches)
        else:
            self.hide_filter_autocomplete()

        self.apply_filters()

    def show_filter_autocomplete(self, matches):
        """Show autocomplete dropdown for filter"""
        self.hide_filter_autocomplete()

        entry = self.filter_entries.get('client_name')
        if not entry:
            return

        self.filter_autocomplete_listbox = tk.Toplevel(self.root)
        self.filter_autocomplete_listbox.wm_overrideredirect(True)
        self.filter_autocomplete_listbox.wm_attributes('-topmost', True)

        listbox = tk.Listbox(self.filter_autocomplete_listbox, font=('Segoe UI', 9),
                            height=min(len(matches), 8), width=40)
        listbox.pack()

        for client in matches:
            display_text = f"{client['client_name']} ({client['client_number']})"
            listbox.insert(tk.END, display_text)

        # Position below entry
        x = entry.winfo_rootx()
        y = entry.winfo_rooty() + entry.winfo_height()
        self.filter_autocomplete_listbox.geometry(f"+{x}+{y}")

        listbox.bind('<ButtonRelease-1>', self.select_filter_autocomplete)
        listbox.bind('<Return>', self.select_filter_autocomplete)

        self.filter_autocomplete_matches = matches

    def hide_filter_autocomplete(self):
        """Hide filter autocomplete dropdown"""
        if self.filter_autocomplete_listbox:
            self.filter_autocomplete_listbox.destroy()
            self.filter_autocomplete_listbox = None

    def handle_filter_autocomplete_keys(self, event):
        """Handle Up/Down/Return/Escape in filter autocomplete"""
        if not self.filter_autocomplete_listbox:
            return

        listbox = self.filter_autocomplete_listbox.winfo_children()[0]

        if event.keysym == 'Down':
            current = listbox.curselection()
            if current:
                next_idx = min(current[0] + 1, listbox.size() - 1)
            else:
                next_idx = 0
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(next_idx)
            listbox.see(next_idx)

        elif event.keysym == 'Up':
            current = listbox.curselection()
            if current:
                prev_idx = max(current[0] - 1, 0)
            else:
                prev_idx = listbox.size() - 1
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(prev_idx)
            listbox.see(prev_idx)

        elif event.keysym == 'Return':
            self.select_filter_autocomplete(event)

        elif event.keysym == 'Escape':
            self.hide_filter_autocomplete()

    def select_filter_autocomplete(self, event):
        """Select item from filter autocomplete dropdown"""
        if not self.filter_autocomplete_listbox:
            return

        listbox = self.filter_autocomplete_listbox.winfo_children()[0]
        selection = listbox.curselection()

        if selection and hasattr(self, 'filter_autocomplete_matches'):
            idx = selection[0]
            client = self.filter_autocomplete_matches[idx]

            # Fill both client name and number
            self.filter_vars['client_name'].set(client['client_name'])
            self.filter_vars['client_number'].set(client['client_number'])

            self.hide_filter_autocomplete()
            self.apply_filters()

    def on_filter_client_name_focus_out(self, event):
        """Auto-fill client number when leaving client name filter field"""
        # Small delay to allow autocomplete selection
        self.root.after(150, self._check_and_fill_filter_client_number)

    def _check_and_fill_filter_client_number(self):
        """Fill client number in filter based on client name"""
        self.hide_filter_autocomplete()

        client_name = self.filter_vars['client_name'].get().strip()
        if not client_name:
            return

        # Find matching client
        clients = self.db.get_all_clients()
        for client in clients:
            if client['client_name'].lower() == client_name.lower():
                self.filter_vars['client_number'].set(client['client_number'])
                self.apply_filters()
                break

    def on_record_select(self, event):
        """Auto-fill filter fields when a record is selected in the table"""
        selection = self.all_records_tree.selection()
        if not selection:
            return

        # Get values from selected row
        item = self.all_records_tree.item(selection[0])
        values = item['values']

        if values and len(values) >= 2:
            # values: (date, client_name, client_number, type, friend, work_desc, amount, notes)
            client_name = values[1]  # שם לקוח
            client_number = values[2]  # מספר לקוח

            # Fill filter fields
            self.filter_vars['client_name'].set(client_name)
            self.filter_vars['client_number'].set(client_number)

    def edit_selected_record(self):
        """Load selected record into form for editing"""
        selection = self.all_records_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "נא לבחור רשומה לעריכה")
            return

        item = self.all_records_tree.item(selection[0])
        record_id = int(item['text'])

        # Get full record from database
        record = self.db.get_billing_by_id(record_id)
        if not record:
            messagebox.showerror("שגיאה", "לא נמצאה רשומה")
            return

        # Switch to data entry tab
        self.notebook.select(0)

        # Load data into form
        self.selected_record_id = record_id

        # Set date
        date_obj = datetime.strptime(record['date'], '%Y-%m-%d')
        self.fields['date'].set_date(date_obj)

        # Set other fields
        self.client_name_var.set(record['client_name'])
        self.client_number_var.set(record['client_number'])

        self.work_type_var.set(record['work_type'])
        self.on_work_type_change()

        if record['work_type'] == "חיוב לחברים" and record.get('friend_name'):
            self.friend_name_entry.insert(0, record['friend_name'])
        elif record['work_type'] == "חיוב ללקוח" and record.get('work_description'):
            self.work_desc_entry.insert(0, record['work_description'])

        if record.get('amount'):
            self.fields['amount'].delete(0, tk.END)
            self.fields['amount'].insert(0, str(record['amount']))

        if record.get('notes'):
            self.notes_text.delete("1.0", tk.END)
            self.notes_text.insert("1.0", record['notes'])

        # Enable update button, disable save
        self.save_btn.config(state='disabled')
        self.update_btn.config(state='normal')

    def delete_selected_record(self):
        """Delete selected record"""
        selection = self.all_records_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "נא לבחור רשומה למחיקה")
            return

        item = self.all_records_tree.item(selection[0])
        record_id = int(item['text'])

        # Confirm deletion
        response = messagebox.askyesno("אישור מחיקה",
                                      f"האם אתה בטוח שברצונך למחוק רשומה מספר {record_id}?")

        if response:
            success = self.db.delete_billing(record_id)
            if success:
                messagebox.showinfo("הצלחה", "הרשומה נמחקה בהצלחה")
                self.refresh_all_views()
            else:
                messagebox.showerror("שגיאה", "לא ניתן למחוק את הרשומה")

    def load_current_month(self):
        """Load current month billings"""
        for item in self.current_month_tree.get_children():
            self.current_month_tree.delete(item)

        # Get current month range
        now = datetime.now()
        start_date = datetime(now.year, now.month, 1).strftime('%Y-%m-%d')

        # Last day of month
        last_day = calendar.monthrange(now.year, now.month)[1]
        end_date = datetime(now.year, now.month, last_day).strftime('%Y-%m-%d')

        # Get all billings
        all_billings = self.db.get_all_billings()

        # Filter for current month
        month_billings = [b for b in all_billings
                         if start_date <= b['date'] <= end_date]

        # Calculate summaries
        total_count = len(month_billings)
        total_amount = sum(b['amount'] or 0 for b in month_billings)

        friends_count = len([b for b in month_billings if b['work_type'] == 'חיוב לחברים'])
        client_count = len([b for b in month_billings if b['work_type'] == 'חיוב ללקוח'])

        friends_amount = sum(b['amount'] or 0 for b in month_billings
                           if b['work_type'] == 'חיוב לחברים')
        client_amount = sum(b['amount'] or 0 for b in month_billings
                          if b['work_type'] == 'חיוב ללקוח')

        # Update summary
        for widget in self.current_month_summary_frame.winfo_children():
            widget.destroy()

        summary_text = f"""
        סה"כ חיובים: {total_count} | סה"כ כספי: ₪{total_amount:,.2f}

        חיוב לחברים: {friends_count} חיובים (₪{friends_amount:,.2f})
        חיוב ללקוח: {client_count} חיובים (₪{client_amount:,.2f})
        """

        ttk.Label(self.current_month_summary_frame,
                 text=summary_text,
                 font=('Segoe UI', 10),
                 justify=tk.CENTER).pack()

        # Apply sorting based on user selection
        primary_sort = getattr(self, 'current_month_sort_primary', None)
        secondary_sort = getattr(self, 'current_month_sort_secondary', None)

        # Default values if not initialized yet
        if primary_sort is None or secondary_sort is None:
            month_billings.sort(key=lambda x: (x['client_name'], x['work_type']))
        else:
            primary_sort = primary_sort.get()
            secondary_sort = secondary_sort.get()

            # Map sort values to data keys
            sort_map = {
                'client': 'client_name',
                'date': 'date',
                'number': 'client_number',
                'type': 'work_type',
                'amount': 'amount',
                'friend': 'friend_name',
                'none': None
            }

            # Create sort key function
            def get_sort_value(billing, key):
                if key is None:
                    return ''
                value = billing.get(sort_map[key], '')
                # Handle None values and convert to comparable type
                if value is None:
                    return '' if key != 'amount' else 0
                if key == 'amount':
                    return value if value else 0
                return str(value)

            # Sort with primary and secondary keys
            if secondary_sort == 'none':
                month_billings.sort(key=lambda x: get_sort_value(x, primary_sort))
            else:
                month_billings.sort(key=lambda x: (get_sort_value(x, primary_sort),
                                                  get_sort_value(x, secondary_sort)))

        # Display in tree
        for billing in month_billings:
            self.current_month_tree.insert('', tk.END,
                                          text=billing['id'],
                                          values=(
                                              billing['date'],
                                              billing['client_name'],
                                              billing['client_number'],
                                              billing['work_type'],
                                              billing.get('friend_name', '') or '',
                                              billing.get('work_description', '') or '',
                                              f"{billing['amount']:.2f}" if billing['amount'] else ""
                                          ))

    def select_specific_month(self, month_date):
        """Set date range for a specific month"""
        first_day = datetime(month_date.year, month_date.month, 1)
        last_day_num = calendar.monthrange(month_date.year, month_date.month)[1]
        last_day = datetime(month_date.year, month_date.month, last_day_num)

        self.hist_start_date.set_date(first_day)
        self.hist_end_date.set_date(last_day)

        self.load_historical_data()

    def load_historical_data(self):
        """Load data for selected date range"""
        for item in self.hist_tree.get_children():
            self.hist_tree.delete(item)

        start_date = self.hist_start_date.get_date().strftime('%Y-%m-%d')
        end_date = self.hist_end_date.get_date().strftime('%Y-%m-%d')

        all_billings = self.db.get_all_billings()
        filtered = [b for b in all_billings if start_date <= b['date'] <= end_date]

        # Calculate summaries
        total_count = len(filtered)
        total_amount = sum(b['amount'] or 0 for b in filtered)

        # Update summary
        for widget in self.hist_summary_frame.winfo_children():
            widget.destroy()

        summary_text = f"תקופה: {start_date} עד {end_date} | סה\"כ: {total_count} חיובים | ₪{total_amount:,.2f}"
        ttk.Label(self.hist_summary_frame,
                 text=summary_text,
                 font=('Segoe UI', 10, 'bold')).pack()

        # Apply sorting based on user selection
        primary_sort = getattr(self, 'hist_sort_primary', None)
        secondary_sort = getattr(self, 'hist_sort_secondary', None)

        # Default values if not initialized yet
        if primary_sort is None or secondary_sort is None:
            filtered.sort(key=lambda x: (x['client_name'], x['work_type']))
        else:
            primary_sort = primary_sort.get()
            secondary_sort = secondary_sort.get()

            # Map sort values to data keys
            sort_map = {
                'client': 'client_name',
                'date': 'date',
                'number': 'client_number',
                'type': 'work_type',
                'amount': 'amount',
                'none': None
            }

            # Create sort key function
            def get_sort_value(billing, key):
                if key is None:
                    return ''
                value = billing.get(sort_map[key], '')
                if value is None:
                    return '' if key != 'amount' else 0
                if key == 'amount':
                    return value if value else 0
                return str(value)

            # Sort with primary and secondary keys
            if secondary_sort == 'none':
                filtered.sort(key=lambda x: get_sort_value(x, primary_sort))
            else:
                filtered.sort(key=lambda x: (get_sort_value(x, primary_sort),
                                            get_sort_value(x, secondary_sort)))

        for billing in filtered:
            self.hist_tree.insert('', tk.END,
                                 text=billing['id'],
                                 values=(
                                     billing['date'],
                                     billing['client_name'],
                                     billing['client_number'],
                                     billing['work_type'],
                                     billing.get('friend_name', '') or '',
                                     billing.get('work_description', '') or '',
                                     f"{billing['amount']:.2f}" if billing['amount'] else ""
                                 ))

    def generate_report(self):
        """Generate cumulative report with primary, secondary, and third level sorting"""
        for item in self.report_tree.get_children():
            self.report_tree.delete(item)

        start_date = self.report_start_date.get_date().strftime('%Y-%m-%d')
        end_date = self.report_end_date.get_date().strftime('%Y-%m-%d')
        group_by = self.group_by_var.get()
        group_by_secondary = self.group_by_secondary_var.get()
        group_by_third = self.group_by_third_var.get()

        all_billings = self.db.get_all_billings()
        filtered = [b for b in all_billings if start_date <= b['date'] <= end_date]

        if not filtered:
            messagebox.showinfo("מידע", "לא נמצאו חיובים בטווח התאריכים שנבחר")
            return

        # Convert to DataFrame
        df = pd.DataFrame(filtered)

        # Map group values to column names
        col_map = {
            'client': ('client_name', 'לקוח'),
            'number': ('client_number', 'מספר תיק'),
            'client_number': (['client_name', 'client_number'], 'לקוח + מספר תיק'),
            'type': ('work_type', 'סוג עבודה'),
            'work_desc': ('work_description', 'תיאור עבודה'),
            'friend': ('friend_name', 'שם חבר'),
            'none': (None, None)
        }

        group_col, col_name = col_map[group_by]
        secondary_col, secondary_name = col_map.get(group_by_secondary, (None, None))
        third_col, third_name = col_map.get(group_by_third, (None, None))

        # Handle combined client_number grouping
        is_combined_primary = group_by == 'client_number'

        # Determine grouping level
        has_secondary = group_by_secondary != 'none' and group_by_secondary != group_by
        has_third = group_by_third != 'none' and group_by_third != group_by and group_by_third != group_by_secondary

        # If combined primary, handle it specially regardless of secondary/third
        if is_combined_primary:
            # Combined client + number grouping
            if has_secondary:
                # With secondary grouping
                self.report_tree['columns'] = ('לקוח', 'מספר תיק', secondary_name, 'כמות', 'סכום כולל')
                self.report_tree.column('#0', width=50)
                self.report_tree.column('לקוח', width=150)
                self.report_tree.column('מספר תיק', width=100)
                self.report_tree.column(secondary_name, width=120)
                self.report_tree.column('כמות', width=80)
                self.report_tree.column('סכום כולל', width=120)

                self.report_tree.heading('#0', text='#')
                self.report_tree.heading('לקוח', text='לקוח')
                self.report_tree.heading('מספר תיק', text='מספר תיק')
                self.report_tree.heading(secondary_name, text=secondary_name)
                self.report_tree.heading('כמות', text='כמות')
                self.report_tree.heading('סכום כולל', text='סכום (₪)')

                df[secondary_col] = df[secondary_col].fillna('')

                grouped = df.groupby(['client_name', 'client_number', secondary_col]).agg({
                    'id': 'count',
                    'amount': lambda x: x.fillna(0).sum()
                }).reset_index()

                grouped.columns = ['לקוח', 'מספר תיק', secondary_name, 'כמות', 'סכום']
                grouped = grouped.sort_values(['לקוח', 'מספר תיק', secondary_name])

                row_num = 1
                for idx, row in grouped.iterrows():
                    self.report_tree.insert('', tk.END,
                                           text=row_num,
                                           values=(
                                               row['לקוח'],
                                               row['מספר תיק'],
                                               row[secondary_name],
                                               int(row['כמות']),
                                               f"₪{row['סכום']:,.2f}"
                                           ))
                    row_num += 1

                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           'סה"כ',
                                           '',
                                           '',
                                           int(grouped['כמות'].sum()),
                                           f"₪{grouped['סכום'].sum():,.2f}"
                                       ),
                                       tags=('total',))
            else:
                # Without secondary grouping
                self.report_tree['columns'] = ('לקוח', 'מספר תיק', 'כמות', 'סכום כולל')
                self.report_tree.column('#0', width=50)
                self.report_tree.column('לקוח', width=150)
                self.report_tree.column('מספר תיק', width=100)
                self.report_tree.column('כמות', width=100)
                self.report_tree.column('סכום כולל', width=150)

                self.report_tree.heading('#0', text='#')
                self.report_tree.heading('לקוח', text='לקוח')
                self.report_tree.heading('מספר תיק', text='מספר תיק')
                self.report_tree.heading('כמות', text='כמות חיובים')
                self.report_tree.heading('סכום כולל', text='סכום כולל (₪)')

                grouped = df.groupby(['client_name', 'client_number']).agg({
                    'id': 'count',
                    'amount': lambda x: x.fillna(0).sum()
                }).reset_index()

                grouped.columns = ['לקוח', 'מספר תיק', 'כמות', 'סכום']
                grouped = grouped.sort_values(['לקוח', 'מספר תיק'])

                row_num = 1
                for idx, row in grouped.iterrows():
                    self.report_tree.insert('', tk.END,
                                           text=row_num,
                                           values=(
                                               row['לקוח'],
                                               row['מספר תיק'],
                                               int(row['כמות']),
                                               f"₪{row['סכום']:,.2f}"
                                           ))
                    row_num += 1

                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           'סה"כ',
                                           '',
                                           int(grouped['כמות'].sum()),
                                           f"₪{grouped['סכום'].sum():,.2f}"
                                       ),
                                       tags=('total',))

            self.report_tree.tag_configure('subtotal', background='#e8f4f8', font=('Segoe UI', 10, 'bold'))
            self.report_tree.tag_configure('total', background='#d5dbdb', font=('Segoe UI', 10, 'bold'))
            return

        if has_secondary and has_third:
            # Three level grouping
            self.report_tree['columns'] = (col_name, secondary_name, third_name, 'כמות', 'סכום כולל')
            self.report_tree.column('#0', width=50)
            self.report_tree.column(col_name, width=150)
            self.report_tree.column(secondary_name, width=130)
            self.report_tree.column(third_name, width=150)
            self.report_tree.column('כמות', width=70)
            self.report_tree.column('סכום כולל', width=100)

            self.report_tree.heading('#0', text='#')
            self.report_tree.heading(col_name, text=col_name)
            self.report_tree.heading(secondary_name, text=secondary_name)
            self.report_tree.heading(third_name, text=third_name)
            self.report_tree.heading('כמות', text='כמות')
            self.report_tree.heading('סכום כולל', text='סכום (₪)')

            # Handle None values
            df[secondary_col] = df[secondary_col].fillna('')
            df[third_col] = df[third_col].fillna('')

            # Group by all three columns
            grouped = df.groupby([group_col, secondary_col, third_col]).agg({
                'id': 'count',
                'amount': lambda x: x.fillna(0).sum()
            }).reset_index()

            grouped.columns = [col_name, secondary_name, third_name, 'כמות', 'סכום']
            grouped = grouped.sort_values([col_name, secondary_name, third_name])

            # Calculate subtotals per primary group
            subtotals = grouped.groupby(col_name).agg({
                'כמות': 'sum',
                'סכום': 'sum'
            }).to_dict('index')

            # Insert into tree with subtotals
            row_num = 1
            current_primary = None
            for idx, row in grouped.iterrows():
                # Check if we need to add subtotal for previous primary group
                if current_primary is not None and row[col_name] != current_primary:
                    # Add subtotal row for previous group
                    self.report_tree.insert('', tk.END,
                                           text='',
                                           values=(
                                               f'סה"כ {current_primary}',
                                               '',
                                               '',
                                               int(subtotals[current_primary]['כמות']),
                                               f"₪{subtotals[current_primary]['סכום']:,.2f}"
                                           ),
                                           tags=('subtotal',))

                self.report_tree.insert('', tk.END,
                                       text=row_num,
                                       values=(
                                           row[col_name],
                                           row[secondary_name],
                                           row[third_name],
                                           int(row['כמות']),
                                           f"₪{row['סכום']:,.2f}"
                                       ))
                row_num += 1
                current_primary = row[col_name]

            # Add subtotal for last group
            if current_primary is not None:
                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           f'סה"כ {current_primary}',
                                           '',
                                           '',
                                           int(subtotals[current_primary]['כמות']),
                                           f"₪{subtotals[current_primary]['סכום']:,.2f}"
                                       ),
                                       tags=('subtotal',))

            # Add totals row
            self.report_tree.insert('', tk.END,
                                   text='',
                                   values=(
                                       'סה"כ כללי',
                                       '',
                                       '',
                                       int(grouped['כמות'].sum()),
                                       f"₪{grouped['סכום'].sum():,.2f}"
                                   ),
                                   tags=('total',))

        elif has_secondary:
            # Two level grouping
            self.report_tree['columns'] = (col_name, secondary_name, 'כמות', 'סכום כולל')
            self.report_tree.column('#0', width=50)
            self.report_tree.column(col_name, width=180)
            self.report_tree.column(secondary_name, width=150)
            self.report_tree.column('כמות', width=80)
            self.report_tree.column('סכום כולל', width=120)

            self.report_tree.heading('#0', text='#')
            self.report_tree.heading(col_name, text=col_name)
            self.report_tree.heading(secondary_name, text=secondary_name)
            self.report_tree.heading('כמות', text='כמות')
            self.report_tree.heading('סכום כולל', text='סכום (₪)')

            # Handle None values in secondary column
            df[secondary_col] = df[secondary_col].fillna('')

            # Group by both columns
            grouped = df.groupby([group_col, secondary_col]).agg({
                'id': 'count',
                'amount': lambda x: x.fillna(0).sum()
            }).reset_index()

            grouped.columns = [col_name, secondary_name, 'כמות', 'סכום']
            grouped = grouped.sort_values([col_name, secondary_name])

            # Calculate subtotals per primary group
            subtotals = grouped.groupby(col_name).agg({
                'כמות': 'sum',
                'סכום': 'sum'
            }).to_dict('index')

            # Insert into tree with subtotals
            row_num = 1
            current_primary = None
            for idx, row in grouped.iterrows():
                # Check if we need to add subtotal for previous primary group
                if current_primary is not None and row[col_name] != current_primary:
                    # Add subtotal row for previous group
                    self.report_tree.insert('', tk.END,
                                           text='',
                                           values=(
                                               f'סה"כ {current_primary}',
                                               '',
                                               int(subtotals[current_primary]['כמות']),
                                               f"₪{subtotals[current_primary]['סכום']:,.2f}"
                                           ),
                                           tags=('subtotal',))

                self.report_tree.insert('', tk.END,
                                       text=row_num,
                                       values=(
                                           row[col_name],
                                           row[secondary_name],
                                           int(row['כמות']),
                                           f"₪{row['סכום']:,.2f}"
                                       ))
                row_num += 1
                current_primary = row[col_name]

            # Add subtotal for last group
            if current_primary is not None:
                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           f'סה"כ {current_primary}',
                                           '',
                                           int(subtotals[current_primary]['כמות']),
                                           f"₪{subtotals[current_primary]['סכום']:,.2f}"
                                       ),
                                       tags=('subtotal',))

            # Add totals row
            self.report_tree.insert('', tk.END,
                                   text='',
                                   values=(
                                       'סה"כ כללי',
                                       '',
                                       int(grouped['כמות'].sum()),
                                       f"₪{grouped['סכום'].sum():,.2f}"
                                   ),
                                   tags=('total',))
        else:
            # Single level grouping
            if is_combined_primary:
                # Combined client + number grouping
                self.report_tree['columns'] = ('לקוח', 'מספר תיק', 'כמות', 'סכום כולל')
                self.report_tree.column('#0', width=50)
                self.report_tree.column('לקוח', width=150)
                self.report_tree.column('מספר תיק', width=100)
                self.report_tree.column('כמות', width=100)
                self.report_tree.column('סכום כולל', width=150)

                self.report_tree.heading('#0', text='#')
                self.report_tree.heading('לקוח', text='לקוח')
                self.report_tree.heading('מספר תיק', text='מספר תיק')
                self.report_tree.heading('כמות', text='כמות חיובים')
                self.report_tree.heading('סכום כולל', text='סכום כולל (₪)')

                # Group and aggregate by both columns
                grouped = df.groupby(['client_name', 'client_number']).agg({
                    'id': 'count',
                    'amount': lambda x: x.fillna(0).sum()
                }).reset_index()

                grouped.columns = ['לקוח', 'מספר תיק', 'כמות', 'סכום']
                grouped = grouped.sort_values(['לקוח', 'מספר תיק'])

                # Insert into tree
                row_num = 1
                for idx, row in grouped.iterrows():
                    self.report_tree.insert('', tk.END,
                                           text=row_num,
                                           values=(
                                               row['לקוח'],
                                               row['מספר תיק'],
                                               int(row['כמות']),
                                               f"₪{row['סכום']:,.2f}"
                                           ))
                    row_num += 1

                # Add totals row
                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           'סה"כ',
                                           '',
                                           int(grouped['כמות'].sum()),
                                           f"₪{grouped['סכום'].sum():,.2f}"
                                       ),
                                       tags=('total',))
            else:
                # Regular single column grouping
                self.report_tree['columns'] = (col_name, 'כמות', 'סכום כולל')
                self.report_tree.column('#0', width=50)
                self.report_tree.column(col_name, width=200)
                self.report_tree.column('כמות', width=100)
                self.report_tree.column('סכום כולל', width=150)

                self.report_tree.heading('#0', text='#')
                self.report_tree.heading(col_name, text=col_name)
                self.report_tree.heading('כמות', text='כמות חיובים')
                self.report_tree.heading('סכום כולל', text='סכום כולל (₪)')

                # Group and aggregate
                grouped = df.groupby(group_col).agg({
                    'id': 'count',
                    'amount': lambda x: x.fillna(0).sum()
                }).reset_index()

                grouped.columns = [col_name, 'כמות', 'סכום']
                grouped = grouped.sort_values(col_name)

                # Insert into tree
                row_num = 1
                for idx, row in grouped.iterrows():
                    self.report_tree.insert('', tk.END,
                                           text=row_num,
                                           values=(
                                               row[col_name],
                                               int(row['כמות']),
                                               f"₪{row['סכום']:,.2f}"
                                           ))
                    row_num += 1

                # Add totals row
                self.report_tree.insert('', tk.END,
                                       text='',
                                       values=(
                                           'סה"כ',
                                           int(grouped['כמות'].sum()),
                                           f"₪{grouped['סכום'].sum():,.2f}"
                                       ),
                                       tags=('total',))

        self.report_tree.tag_configure('subtotal', background='#e8f4f8', font=('Segoe UI', 10, 'bold'))
        self.report_tree.tag_configure('total', background='#d5dbdb', font=('Segoe UI', 10, 'bold'))

    def export_to_excel(self):
        """Export all data to Excel with monthly sheets"""
        all_billings = self.db.get_all_billings()

        if not all_billings:
            messagebox.showinfo("מידע", "אין נתונים לייצוא")
            return

        # Ask for save location
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"חיובים_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            df = pd.DataFrame(all_billings)
            df['date'] = pd.to_datetime(df['date'])
            df['month'] = df['date'].dt.to_period('M')

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                # All data sheet
                export_df = df[['date', 'client_name', 'client_number', 'work_type',
                               'friend_name', 'work_description', 'amount', 'notes']].copy()
                export_df.columns = ['תאריך', 'שם לקוח', 'מספר לקוח', 'סוג עבודה',
                                    'שם חבר', 'תיאור עבודה', 'סכום', 'הערות']
                export_df.to_excel(writer, sheet_name='כל הנתונים', index=False)

                # Monthly sheets
                for month in df['month'].unique():
                    month_df = df[df['month'] == month].copy()
                    month_export = month_df[['date', 'client_name', 'client_number', 'work_type',
                                            'friend_name', 'work_description', 'amount', 'notes']].copy()
                    month_export.columns = ['תאריך', 'שם לקוח', 'מספר לקוח', 'סוג עבודה',
                                           'שם חבר', 'תיאור עבודה', 'סכום', 'הערות']

                    sheet_name = str(month).replace('/', '-')[:31]  # Excel limit
                    month_export.to_excel(writer, sheet_name=sheet_name, index=False)

            messagebox.showinfo("הצלחה", f"הנתונים יוצאו בהצלחה לקובץ:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא: {str(e)}")

    def export_report_to_excel(self):
        """Export current report to Excel"""
        if not self.report_tree.get_children():
            messagebox.showinfo("מידע", "אין דוח להצגה. נא ליצור דוח תחילה")
            return

        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"דוח_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Extract data from tree
            data = []
            for item in self.report_tree.get_children():
                values = self.report_tree.item(item)['values']
                data.append(values)

            # Get column names
            columns = [self.report_tree.heading(col)['text']
                      for col in self.report_tree['columns']]

            df = pd.DataFrame(data, columns=columns)
            df.to_excel(filename, index=False)

            messagebox.showinfo("הצלחה", f"הדוח יוצא בהצלחה לקובץ:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא: {str(e)}")

    def generate_friends_report(self):
        """Generate friends billing report grouped by client"""
        # Clear existing items
        for item in self.friends_report_tree.get_children():
            self.friends_report_tree.delete(item)

        # Clear summary
        for widget in self.friends_report_summary.winfo_children():
            widget.destroy()

        start_date = self.friends_report_start_date.get_date().strftime('%Y-%m-%d')
        end_date = self.friends_report_end_date.get_date().strftime('%Y-%m-%d')

        # Get all billings and filter for friends only
        all_billings = self.db.get_all_billings()
        filtered = [b for b in all_billings
                   if start_date <= b['date'] <= end_date
                   and b['work_type'] == 'חיוב לחברים']

        if not filtered:
            messagebox.showinfo("מידע", "לא נמצאו חיובי חברים בטווח התאריכים שנבחר")
            return

        # Convert to DataFrame for easy grouping
        df = pd.DataFrame(filtered)
        df['amount'] = df['amount'].fillna(0)

        # Group by client and friend
        grouped = df.groupby(['client_name', 'client_number', 'friend_name']).agg({
            'amount': 'sum'
        }).reset_index()

        grouped = grouped.sort_values(['client_name', 'friend_name'])

        # Calculate subtotals per client
        client_subtotals = grouped.groupby('client_name').agg({
            'amount': 'sum'
        }).to_dict()['amount']

        # Insert into tree with subtotals
        row_num = 1
        current_client = None
        total_amount = 0

        for idx, row in grouped.iterrows():
            # Check if we need to add subtotal for previous client
            if current_client is not None and row['client_name'] != current_client:
                # Add subtotal row for previous client
                self.friends_report_tree.insert('', tk.END,
                                                text='',
                                                values=(
                                                    f'סה"כ {current_client}',
                                                    '',
                                                    '',
                                                    f"₪{client_subtotals[current_client]:,.2f}"
                                                ),
                                                tags=('subtotal',))

            self.friends_report_tree.insert('', tk.END,
                                            text=row_num,
                                            values=(
                                                row['client_name'],
                                                row['client_number'],
                                                row['friend_name'],
                                                f"₪{row['amount']:,.2f}"
                                            ))
            row_num += 1
            current_client = row['client_name']
            total_amount += row['amount']

        # Add subtotal for last client
        if current_client is not None:
            self.friends_report_tree.insert('', tk.END,
                                            text='',
                                            values=(
                                                f'סה"כ {current_client}',
                                                '',
                                                '',
                                                f"₪{client_subtotals[current_client]:,.2f}"
                                            ),
                                            tags=('subtotal',))

        # Add grand total row
        self.friends_report_tree.insert('', tk.END,
                                        text='',
                                        values=(
                                            'סה"כ כללי',
                                            '',
                                            '',
                                            f"₪{total_amount:,.2f}"
                                        ),
                                        tags=('total',))

        # Configure tags
        self.friends_report_tree.tag_configure('subtotal', background='#e8f4f8', font=('Segoe UI', 10, 'bold'))
        self.friends_report_tree.tag_configure('total', background='#d5dbdb', font=('Segoe UI', 10, 'bold'))

        # Show summary
        num_clients = len(grouped['client_name'].unique())
        num_friends = len(grouped)
        summary_text = f"תקופה: {start_date} עד {end_date} | {num_clients} לקוחות | {num_friends} חיובי חברים | סה\"כ: ₪{total_amount:,.2f}"
        ttk.Label(self.friends_report_summary,
                 text=summary_text,
                 font=('Segoe UI', 10, 'bold')).pack()

    def export_friends_report_to_excel(self):
        """Export friends billing report to Excel"""
        if not self.friends_report_tree.get_children():
            messagebox.showinfo("מידע", "אין דוח להצגה. נא ליצור דוח תחילה")
            return

        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"דוח_חיובי_חברים_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Get date range for the report
            start_date = self.friends_report_start_date.get_date().strftime('%Y-%m-%d')
            end_date = self.friends_report_end_date.get_date().strftime('%Y-%m-%d')

            # Get all billings and filter for friends only
            all_billings = self.db.get_all_billings()
            filtered = [b for b in all_billings
                       if start_date <= b['date'] <= end_date
                       and b['work_type'] == 'חיוב לחברים']

            if not filtered:
                messagebox.showinfo("מידע", "אין נתונים לייצוא")
                return

            # Convert to DataFrame
            df = pd.DataFrame(filtered)
            df['amount'] = df['amount'].fillna(0)

            # Group by client and friend
            grouped = df.groupby(['client_name', 'client_number', 'friend_name']).agg({
                'amount': 'sum'
            }).reset_index()

            grouped = grouped.sort_values(['client_name', 'friend_name'])

            # Calculate subtotals per client
            client_subtotals = grouped.groupby('client_name').agg({
                'amount': 'sum'
            }).reset_index()
            client_subtotals.columns = ['client_name', 'subtotal']

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                # Main report sheet with subtotals
                report_data = []
                current_client = None

                for idx, row in grouped.iterrows():
                    if current_client is not None and row['client_name'] != current_client:
                        # Add subtotal row
                        subtotal = client_subtotals[client_subtotals['client_name'] == current_client]['subtotal'].values[0]
                        report_data.append({
                            'לקוח': f'סה"כ {current_client}',
                            'מספר לקוח': '',
                            'שם חבר': '',
                            'סכום': subtotal
                        })

                    report_data.append({
                        'לקוח': row['client_name'],
                        'מספר לקוח': row['client_number'],
                        'שם חבר': row['friend_name'],
                        'סכום': row['amount']
                    })
                    current_client = row['client_name']

                # Add last subtotal
                if current_client is not None:
                    subtotal = client_subtotals[client_subtotals['client_name'] == current_client]['subtotal'].values[0]
                    report_data.append({
                        'לקוח': f'סה"כ {current_client}',
                        'מספר לקוח': '',
                        'שם חבר': '',
                        'סכום': subtotal
                    })

                # Add grand total
                report_data.append({
                    'לקוח': 'סה"כ כללי',
                    'מספר לקוח': '',
                    'שם חבר': '',
                    'סכום': grouped['amount'].sum()
                })

                report_df = pd.DataFrame(report_data)
                report_df.to_excel(writer, sheet_name='דוח חיובי חברים', index=False)

                # Summary by client sheet
                summary_df = client_subtotals.copy()
                summary_df.columns = ['לקוח', 'סה"כ סכום']
                summary_df = summary_df.sort_values('לקוח')

                # Add total row
                total_row = pd.DataFrame([{'לקוח': 'סה"כ כללי', 'סה"כ סכום': summary_df['סה"כ סכום'].sum()}])
                summary_df = pd.concat([summary_df, total_row], ignore_index=True)

                summary_df.to_excel(writer, sheet_name='סיכום לפי לקוח', index=False)

            messagebox.showinfo("הצלחה", f"הדוח יוצא בהצלחה לקובץ:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא: {str(e)}")

    def refresh_all_views(self):
        """Refresh all data views"""
        self.load_all_records()
        self.load_current_month()

    # ============ Clients Tab ============

    def create_clients_tab(self):
        """Create clients management tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="לקוחות")

        # Main container
        main_frame = tk.Frame(tab, bg='white')
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Top frame - buttons and category filter
        top_frame = tk.Frame(main_frame, bg='white')
        top_frame.pack(fill=tk.X, pady=(0, 10))

        # Import button
        import_btn = tk.Button(top_frame,
                               text="ייבא מאקסל",
                               command=self.import_clients_from_excel,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#27ae60',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        import_btn.pack(side=tk.RIGHT, padx=5)

        # Add client button
        add_client_btn = tk.Button(top_frame,
                                   text="הוסף לקוח",
                                   command=self.show_add_client_dialog,
                                   font=('Segoe UI', 10, 'bold'),
                                   bg='#3498db',
                                   fg='white',
                                   padx=15,
                                   pady=5,
                                   cursor='hand2')
        add_client_btn.pack(side=tk.RIGHT, padx=5)

        # Delete client button
        delete_client_btn = tk.Button(top_frame,
                                      text="מחק לקוח",
                                      command=self.delete_selected_client,
                                      font=('Segoe UI', 10, 'bold'),
                                      bg='#e74c3c',
                                      fg='white',
                                      padx=15,
                                      pady=5,
                                      cursor='hand2')
        delete_client_btn.pack(side=tk.RIGHT, padx=5)

        # Category filter
        tk.Label(top_frame, text="סנן לפי קטגוריה:", font=('Segoe UI', 10), bg='white').pack(side=tk.RIGHT, padx=(10, 5))

        self.client_category_var = tk.StringVar(value="הכל")
        self.client_category_combo = ttk.Combobox(top_frame,
                                                   textvariable=self.client_category_var,
                                                   state='readonly',
                                                   width=25,
                                                   font=('Segoe UI', 10))
        self.client_category_combo.pack(side=tk.RIGHT, padx=5)
        self.client_category_combo.bind('<<ComboboxSelected>>', lambda e: self.load_clients())

        # Clients count label
        self.clients_count_label = tk.Label(top_frame, text="", font=('Segoe UI', 10), bg='white')
        self.clients_count_label.pack(side=tk.LEFT, padx=10)

        # Treeview for clients
        tree_frame = tk.Frame(main_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        columns = ('category', 'client_name', 'client_number')
        self.clients_tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=20)

        # Define headings
        self.clients_tree.heading('category', text='קטגוריה')
        self.clients_tree.heading('client_name', text='שם לקוח')
        self.clients_tree.heading('client_number', text='מספר תיק')

        # Define columns width
        self.clients_tree.column('category', width=150, anchor='e')
        self.clients_tree.column('client_name', width=300, anchor='e')
        self.clients_tree.column('client_number', width=100, anchor='center')

        # Tag for main clients (bold)
        self.clients_tree.tag_configure('main_client', background='#e8f4fd', font=('Segoe UI', 10, 'bold'))

        # Scrollbars
        v_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.clients_tree.yview)
        h_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.clients_tree.xview)
        self.clients_tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        # Pack
        self.clients_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # Double-click to select client for billing
        self.clients_tree.bind('<Double-1>', self.select_client_for_billing)

        # Load initial data
        self.load_clients()

    def load_clients(self):
        """Load clients into treeview"""
        # Clear existing
        for item in self.clients_tree.get_children():
            self.clients_tree.delete(item)

        # Get clients
        selected_category = self.client_category_var.get()
        if selected_category == "הכל":
            clients = self.db.get_all_clients()
        else:
            clients = self.db.get_clients_by_category(selected_category)

        # Update categories combo
        categories = self.db.get_all_categories()
        self.client_category_combo['values'] = ["הכל"] + categories

        # Group clients by category and sort (main client first)
        from collections import defaultdict
        grouped = defaultdict(list)
        for client in clients:
            grouped[client['category']].append(client)

        # Sort categories
        sorted_categories = sorted(grouped.keys())

        # Map of categories to their main client (when different from category name)
        category_main_clients = {
            'מילואות': 'מילואות אגש"ח בע"מ'
        }

        # Insert clients - main client first (where client_name == category or specified main client)
        for category in sorted_categories:
            category_clients = grouped[category]
            # Separate main client from sub-clients
            main_client = None
            sub_clients = []

            # Check if this category has a custom main client
            main_client_name = category_main_clients.get(category, category)

            for client in category_clients:
                if client['client_name'] == main_client_name:
                    main_client = client
                else:
                    sub_clients.append(client)

            # Sort sub-clients by name
            sub_clients.sort(key=lambda x: x['client_name'])

            # Insert main client first (bold)
            if main_client:
                self.clients_tree.insert('', tk.END, values=(
                    main_client['category'],
                    main_client['client_name'],
                    main_client['client_number'] or ''
                ), tags=('main_client',))

            # Insert sub-clients
            for client in sub_clients:
                self.clients_tree.insert('', tk.END, values=(
                    client['category'],
                    client['client_name'],
                    client['client_number'] or ''
                ))

        # Update count
        self.clients_count_label.config(text=f"סה\"כ: {len(clients)} לקוחות")

    def import_clients_from_excel(self):
        """Import clients from Excel file"""
        filename = filedialog.askopenfilename(
            title="בחר קובץ אקסל",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")],
            initialdir=r"C:\Users\Uzir\Desktop\ai\חיובי לקוחות 7.1.2025\לקוחות ומספרי תיקים"
        )

        if not filename:
            return

        try:
            # Read Excel file
            df = pd.read_excel(filename, sheet_name='שיבוץ')

            # Parse the data - find categories and clients
            clients_data = []
            current_category = None

            # Special categories that don't have a number prefix (use stripped names)
            # Note: כפר גליקסון appears twice in Excel (row 101 without number, row 130 with number 10)
            # We skip it here to avoid duplicates - it will be imported as category #10
            special_categories = [
                'קבוצת או וי סקיור בע"מ',
                'השחר העולה תעשיות ממתקים בע"מ',
                'מילואות',
                'רפת נטופה'
            ]

            # Map of categories to their main client (for proper display order)
            # The main client should appear first and be highlighted
            category_main_clients = {
                'מילואות': 'מילואות אגש"ח בע"מ'
            }

            # Map of clients that should be reassigned to a different category
            # (for clients that appear in wrong place in Excel)
            client_category_overrides = {
                'דגת הארץ אגש"ח בע"מ': 'ניר דוד'
            }

            # Clients to skip when importing under specific categories
            # (they already exist in another category)
            skip_clients_in_category = {
                'השחר העולה תעשיות ממתקים בע"מ': [
                    'אומגה תעשיות כפר גליקסון (1975) שותפות',
                    'אחזקות כפר גליקסון',
                    'אנרגיה סולרית כפר גליקסון',
                    'ברקנית אגש"ח',
                    'ועד מקומי כפר גליקסון',
                    'כפר גליקסון'
                ]
            }

            for idx, row in df.iterrows():
                first_col = row.iloc[0]
                second_col = row.iloc[1]
                third_col = row.iloc[2]

                # Check if this is a category row (has a number in first column)
                if pd.notna(first_col) and str(first_col).strip() not in ['', 'רשימת לקוחות - עוזי']:
                    try:
                        int(first_col)
                        # This is a category header
                        current_category = str(second_col).strip() if pd.notna(second_col) else None
                        # Also add the category as a client
                        if current_category and pd.notna(third_col):
                            clients_data.append({
                                'category': current_category,
                                'client_name': current_category,
                                'client_number': str(third_col).strip()
                            })
                    except (ValueError, TypeError):
                        pass
                elif pd.notna(second_col):
                    client_name = str(second_col).strip()
                    client_number = str(third_col).strip() if pd.notna(third_col) else ''

                    # Check if this is a special category (like "קבוצת או וי סקיור")
                    if client_name in special_categories:
                        current_category = client_name
                        # Only add as client if it has a client number
                        if client_name and client_number:
                            clients_data.append({
                                'category': current_category,
                                'client_name': current_category,
                                'client_number': client_number
                            })
                    elif current_category and client_name:
                        # Check if this client should be skipped in current category
                        skip_list = skip_clients_in_category.get(current_category, [])
                        if client_name in skip_list:
                            continue  # Skip this client - already exists in another category

                        # This is a client under current category
                        # Check if this client needs to be reassigned to a different category
                        actual_category = client_category_overrides.get(client_name, current_category)
                        clients_data.append({
                            'category': actual_category,
                            'client_name': client_name,
                            'client_number': client_number
                        })

            if not clients_data:
                messagebox.showwarning("אזהרה", "לא נמצאו לקוחות בקובץ")
                return

            # Ask if user wants to replace or add
            result = messagebox.askyesnocancel(
                "ייבוא לקוחות",
                f"נמצאו {len(clients_data)} לקוחות.\n\n"
                "האם למחוק את כל הלקוחות הקיימים ולייבא מחדש?\n\n"
                "כן = מחק והחלף\n"
                "לא = הוסף לקיימים\n"
                "ביטול = בטל פעולה"
            )

            if result is None:  # Cancel
                return
            elif result:  # Yes - replace
                self.db.delete_all_clients()

            # Import clients
            count = self.db.import_clients_from_data(clients_data)

            # Refresh views
            self.load_clients()
            # Also refresh audit tracking to include new clients
            self.load_audit_tracking()
            # Also refresh tax tracking
            if hasattr(self, 'tax_tree'):
                self.load_tax_tracking()

            messagebox.showinfo("הצלחה", f"יובאו {count} לקוחות בהצלחה!")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייבוא: {str(e)}")

    def select_client_for_billing(self, event):
        """Select client and go to billing form"""
        selection = self.clients_tree.selection()
        if not selection:
            return

        item = self.clients_tree.item(selection[0])
        values = item['values']

        # Get client data
        client_name = values[1]
        client_number = values[2]

        # Switch to data entry tab
        self.notebook.select(0)

        # Fill in client data
        self.client_name_var.set(client_name)
        self.client_number_var.set(client_number)

        messagebox.showinfo("לקוח נבחר", f"נבחר: {client_name}\nמספר תיק: {client_number}")

    def delete_selected_client(self):
        """Delete the selected client from the list"""
        selection = self.clients_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור לקוח למחיקה")
            return

        item = self.clients_tree.item(selection[0])
        values = item['values']
        client_name = values[1]
        client_number = values[2]

        # Confirm deletion
        result = messagebox.askyesno(
            "אישור מחיקה",
            f"האם למחוק את הלקוח?\n\nשם: {client_name}\nמספר תיק: {client_number}"
        )

        if not result:
            return

        # Find and delete client
        client = self.db.get_client_by_name_and_number(client_name, str(client_number))
        if client:
            self.db.delete_client(client['id'])
            self.load_clients()
            # Also refresh audit tracking
            self.load_audit_tracking()
            # Also refresh tax tracking
            if hasattr(self, 'tax_tree'):
                self.load_tax_tracking()
            messagebox.showinfo("הצלחה", "הלקוח נמחק בהצלחה")
        else:
            messagebox.showerror("שגיאה", "לא נמצא הלקוח במסד הנתונים")

    def show_add_client_dialog(self):
        """Show dialog to add a new client"""
        dialog = tk.Toplevel(self.root)
        dialog.title("הוספת לקוח חדש")
        dialog.geometry("400x350")
        dialog.configure(bg='white')
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # Center the dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - dialog.winfo_width()) // 2
        y = (dialog.winfo_screenheight() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        title_label = tk.Label(dialog, text="הוספת לקוח חדש", font=('Segoe UI', 14, 'bold'),
                               bg='white', fg='#2c3e50')
        title_label.pack(pady=20)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(fill=tk.BOTH, expand=True, padx=30)

        # Category field
        tk.Label(form_frame, text="קטגוריה:", font=('Segoe UI', 10), bg='white').grid(
            row=0, column=0, sticky='e', pady=10, padx=(0, 10))

        categories = self.db.get_all_categories()
        category_var = tk.StringVar()
        category_combo = ttk.Combobox(form_frame, textvariable=category_var,
                                       values=categories, width=25, font=('Segoe UI', 10))
        category_combo.grid(row=0, column=1, sticky='w', pady=10)

        # Client name field
        tk.Label(form_frame, text="שם לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=1, column=0, sticky='e', pady=10, padx=(0, 10))

        name_entry = tk.Entry(form_frame, width=28, font=('Segoe UI', 10))
        name_entry.grid(row=1, column=1, sticky='w', pady=10)

        # Client number field
        tk.Label(form_frame, text="מספר תיק:", font=('Segoe UI', 10), bg='white').grid(
            row=2, column=0, sticky='e', pady=10, padx=(0, 10))

        number_entry = tk.Entry(form_frame, width=28, font=('Segoe UI', 10))
        number_entry.grid(row=2, column=1, sticky='w', pady=10)

        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_client():
            category = category_var.get().strip()
            name = name_entry.get().strip()
            number = number_entry.get().strip()

            if not category:
                messagebox.showwarning("אזהרה", "יש להזין קטגוריה")
                return
            if not name:
                messagebox.showwarning("אזהרה", "יש להזין שם לקוח")
                return

            # Add client to database
            self.db.add_client(category, name, number)
            self.load_clients()
            # Also refresh audit tracking to include the new client
            self.load_audit_tracking()
            # Also refresh tax tracking
            if hasattr(self, 'tax_tree'):
                self.load_tax_tracking()
            messagebox.showinfo("הצלחה", f"הלקוח '{name}' נוסף בהצלחה!")
            dialog.destroy()

        save_btn = tk.Button(btn_frame, text="שמור", command=save_client,
                            font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                            padx=20, pady=5, cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=10)

        cancel_btn = tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                              font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                              padx=20, pady=5, cursor='hand2')
        cancel_btn.pack(side=tk.RIGHT, padx=10)

    def create_audit_tracking_tab(self):
        """Create tab for audit tracking"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="מעקב ביקורת")

        # Top frame with buttons
        top_frame = tk.Frame(tab, bg='white')
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        # Add audit button
        add_audit_btn = tk.Button(top_frame,
                                  text="הוסף מעקב",
                                  command=self.show_add_audit_dialog,
                                  font=('Segoe UI', 10, 'bold'),
                                  bg='#27ae60',
                                  fg='white',
                                  padx=15,
                                  pady=5,
                                  cursor='hand2')
        add_audit_btn.pack(side=tk.RIGHT, padx=5)

        # Edit audit button
        edit_audit_btn = tk.Button(top_frame,
                                   text="ערוך מעקב",
                                   command=self.edit_selected_audit,
                                   font=('Segoe UI', 10, 'bold'),
                                   bg='#3498db',
                                   fg='white',
                                   padx=15,
                                   pady=5,
                                   cursor='hand2')
        edit_audit_btn.pack(side=tk.RIGHT, padx=5)

        # Delete audit button
        delete_audit_btn = tk.Button(top_frame,
                                     text="מחק מעקב",
                                     command=self.delete_selected_audit,
                                     font=('Segoe UI', 10, 'bold'),
                                     bg='#e74c3c',
                                     fg='white',
                                     padx=15,
                                     pady=5,
                                     cursor='hand2')
        delete_audit_btn.pack(side=tk.RIGHT, padx=5)

        # Export to Excel button
        export_btn = tk.Button(top_frame,
                               text="ייצא לאקסל",
                               command=self.export_audit_to_excel,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#9b59b6',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        export_btn.pack(side=tk.RIGHT, padx=5)

        # Count label
        self.audit_count_label = tk.Label(top_frame, text="סה\"כ: 0 רשומות",
                                          font=('Segoe UI', 10), bg='white')
        self.audit_count_label.pack(side=tk.LEFT, padx=10)

        # Treeview for audit records
        tree_frame = tk.Frame(tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Scrollbars
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        columns = ('category', 'client_name', 'client_number', 'status', 'material_received', 'draft_sent', 'report_signed', 'notes')
        self.audit_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                       yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.config(command=self.audit_tree.yview)
        x_scroll.config(command=self.audit_tree.xview)

        # Define columns
        self.audit_tree.heading('category', text='קטגוריה')
        self.audit_tree.heading('client_name', text='שם לקוח')
        self.audit_tree.heading('client_number', text='מספר תיק')
        self.audit_tree.heading('status', text='סטטוס')
        self.audit_tree.heading('material_received', text='קבלת חומר')
        self.audit_tree.heading('draft_sent', text='שליחת טיוטה')
        self.audit_tree.heading('report_signed', text='חתימה על דוח')
        self.audit_tree.heading('notes', text='הערות')

        self.audit_tree.column('category', width=150, anchor='e')
        self.audit_tree.column('client_name', width=200, anchor='e')
        self.audit_tree.column('client_number', width=100, anchor='center')
        self.audit_tree.column('status', width=120, anchor='center')
        self.audit_tree.column('material_received', width=120, anchor='center')
        self.audit_tree.column('draft_sent', width=120, anchor='center')
        self.audit_tree.column('report_signed', width=120, anchor='center')
        self.audit_tree.column('notes', width=200, anchor='e')

        # Configure tags for status colors
        self.audit_tree.tag_configure('not_started', background='#ffcccc')  # Light red
        self.audit_tree.tag_configure('material_received', background='#ffffcc')  # Light yellow
        self.audit_tree.tag_configure('draft_sent', background='#cce5ff')  # Light blue
        self.audit_tree.tag_configure('completed', background='#ccffcc')  # Light green

        # Configure tags for delay warnings (overrides status colors)
        self.audit_tree.tag_configure('delay_warning', background='#ffff00')  # Yellow - 7+ days
        self.audit_tree.tag_configure('delay_critical', background='#ff6666')  # Red - 14+ days

        # Pack treeview and scrollbars
        y_scroll.pack(side=tk.LEFT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.audit_tree.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Bind double-click to edit
        self.audit_tree.bind('<Double-1>', lambda e: self.edit_selected_audit())

        # Load data
        self.load_audit_tracking()

    def load_audit_tracking(self):
        """Load all clients with their audit tracking status"""
        # Clear existing items
        for item in self.audit_tree.get_children():
            self.audit_tree.delete(item)

        # Get all clients from clients list
        all_clients = self.db.get_all_clients()

        # Get all audit records and create a lookup by client_number
        audit_records = self.db.get_all_audit_tracking()
        audit_lookup = {record['client_number']: record for record in audit_records}

        # Counters for statistics
        total_clients = len(all_clients)
        not_started_count = 0
        in_progress_count = 0
        completed_count = 0

        for client in all_clients:
            client_number = client.get('client_number', '')
            audit_record = audit_lookup.get(client_number)

            if audit_record:
                # Has audit tracking data
                material_date_raw = audit_record.get('material_received_date')
                draft_date_raw = audit_record.get('draft_sent_date')
                signed_date_raw = audit_record.get('report_signed_date')

                material_date = self.format_date_display(material_date_raw)
                draft_date = self.format_date_display(draft_date_raw)
                signed_date = self.format_date_display(signed_date_raw)
                notes = audit_record.get('notes') or ''
                audit_id = str(audit_record['id'])

                # Determine status
                if signed_date:
                    status = 'הושלם'
                    tag = 'completed'
                    completed_count += 1
                elif draft_date:
                    status = 'נשלחה טיוטה'
                    tag = 'draft_sent'
                    in_progress_count += 1
                elif material_date:
                    status = 'התקבל חומר'
                    tag = 'material_received'
                    in_progress_count += 1
                else:
                    status = 'טרם התחיל'
                    tag = 'not_started'
                    not_started_count += 1

                # Check for delay - only if material received but draft not sent yet
                delay_tag = None
                if material_date_raw and not draft_date_raw:
                    try:
                        material_date_obj = datetime.strptime(material_date_raw, '%Y-%m-%d')
                        days_passed = (datetime.now() - material_date_obj).days
                        if days_passed >= 14:
                            delay_tag = 'delay_critical'
                        elif days_passed >= 7:
                            delay_tag = 'delay_warning'
                    except:
                        pass
            else:
                # No audit tracking data - not started
                material_date = ''
                draft_date = ''
                signed_date = ''
                notes = ''
                audit_id = 'new'
                status = 'טרם התחיל'
                tag = 'not_started'
                not_started_count += 1
                delay_tag = None

            # Build tags list
            tags_list = [audit_id, tag]
            if delay_tag:
                tags_list.append(delay_tag)

            self.audit_tree.insert('', tk.END, values=(
                client.get('category', ''),
                client['client_name'],
                client_number,
                status,
                material_date,
                draft_date,
                signed_date,
                notes
            ), tags=tuple(tags_list))

        # Update count with statistics
        self.audit_count_label.config(
            text=f"סה\"כ: {total_clients} לקוחות | טרם התחיל: {not_started_count} | בתהליך: {in_progress_count} | הושלם: {completed_count}"
        )

    def format_date_display(self, date_str):
        """Format date string for display (YYYY-MM-DD to DD/MM/YYYY)"""
        if not date_str:
            return ''
        try:
            from datetime import datetime
            date_obj = datetime.strptime(date_str, '%Y-%m-%d')
            return date_obj.strftime('%d/%m/%Y')
        except:
            return date_str

    def export_audit_to_excel(self):
        """Export audit tracking data to Excel file"""
        # Ask for save location
        filename = filedialog.asksaveasfilename(
            title="שמור קובץ אקסל",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"מעקב_ביקורת_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Get all data from treeview
            data = []
            for item in self.audit_tree.get_children():
                values = self.audit_tree.item(item)['values']
                data.append({
                    'קטגוריה': values[0],
                    'שם לקוח': values[1],
                    'מספר תיק': values[2],
                    'סטטוס': values[3],
                    'קבלת חומר': values[4],
                    'שליחת טיוטה': values[5],
                    'חתימה על דוח': values[6],
                    'הערות': values[7]
                })

            # Create DataFrame and export
            df = pd.DataFrame(data)

            # Export to Excel with formatting
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='מעקב ביקורת')

                # Get workbook and worksheet for formatting
                workbook = writer.book
                worksheet = writer.sheets['מעקב ביקורת']

                # Adjust column widths
                column_widths = {
                    'A': 20,  # קטגוריה
                    'B': 35,  # שם לקוח
                    'C': 12,  # מספר תיק
                    'D': 15,  # סטטוס
                    'E': 15,  # קבלת חומר
                    'F': 15,  # שליחת טיוטה
                    'G': 15,  # חתימה על דוח
                    'H': 30   # הערות
                }

                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width

                # Set RTL direction for the sheet
                worksheet.sheet_view.rightToLeft = True

            messagebox.showinfo("הצלחה", f"הקובץ נשמר בהצלחה:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא לאקסל:\n{str(e)}")

    def show_add_audit_dialog(self):
        """Show dialog to add a new audit tracking record"""
        # Check if a row is selected - if so, use that client's info
        selection = self.audit_tree.selection()
        if selection:
            item = self.audit_tree.item(selection[0])
            values = item['values']
            client_name = values[1]  # client_name is at index 1
            client_number = values[2]  # client_number is at index 2
            self.show_audit_dialog(edit_mode=False, client_name=client_name, client_number=client_number)
        else:
            self.show_audit_dialog(edit_mode=False)

    def edit_selected_audit(self):
        """Edit the selected audit record"""
        selection = self.audit_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה לעריכה")
            return

        item = self.audit_tree.item(selection[0])
        tags = item['tags']
        values = item['values']

        # Get client info from selected row
        client_name = values[1]  # client_name is at index 1
        client_number = values[2]  # client_number is at index 2

        # Check if this is a new record (no audit tracking yet) or existing
        if tags[0] == 'new':
            # New - create new audit record
            self.show_audit_dialog(edit_mode=False, client_name=client_name, client_number=client_number)
        else:
            # Existing - edit by ID, also pass client info
            audit_id = int(tags[0])
            self.show_audit_dialog(edit_mode=True, audit_id=audit_id, client_name=client_name, client_number=client_number)

    def delete_selected_audit(self):
        """Delete the selected audit record (reset to not started)"""
        selection = self.audit_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה למחיקה")
            return

        item = self.audit_tree.item(selection[0])
        tags = item['tags']
        client_name = item['values'][1]  # client_name is at index 1

        if tags[0] == 'new':
            messagebox.showinfo("מידע", "לקוח זה טרם התחיל תהליך ביקורת")
            return

        if messagebox.askyesno("אישור מחיקה", f"האם לאפס את המעקב עבור '{client_name}'?\nהסטטוס יחזור ל'טרם התחיל'"):
            audit_id = int(tags[0])
            if self.db.delete_audit_tracking(audit_id):
                self.load_audit_tracking()
                messagebox.showinfo("הצלחה", "המעקב אופס בהצלחה")
            else:
                messagebox.showerror("שגיאה", "לא ניתן לאפס את המעקב")

    def show_audit_dialog(self, edit_mode=False, audit_id=None, client_name=None, client_number=None):
        """Show dialog for adding/editing audit tracking"""
        dialog = tk.Toplevel(self.root)
        dialog.title("עריכת מעקב ביקורת" if edit_mode else "עדכון מעקב ביקורת")
        dialog.geometry("500x450")
        dialog.configure(bg='white')
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # Center the dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - dialog.winfo_width()) // 2
        y = (dialog.winfo_screenheight() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        title_text = "עריכת מעקב ביקורת" if edit_mode else "עדכון מעקב ביקורת"
        title_label = tk.Label(dialog, text=title_text, font=('Segoe UI', 14, 'bold'),
                               bg='white', fg='#2c3e50')
        title_label.pack(pady=20)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(fill=tk.BOTH, expand=True, padx=30)

        # Client name field (read-only if pre-filled)
        tk.Label(form_frame, text="שם לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=0, column=0, sticky='e', pady=10, padx=(0, 10))

        audit_client_name_var = tk.StringVar()
        if client_name:
            audit_client_name_var.set(client_name)
        name_entry = ttk.Entry(form_frame, textvariable=audit_client_name_var, width=30, font=('Segoe UI', 10))
        name_entry.grid(row=0, column=1, sticky='w', pady=10)
        if client_name:
            name_entry.config(state='readonly')

        # Client number field (read-only if pre-filled)
        tk.Label(form_frame, text="מספר תיק:", font=('Segoe UI', 10), bg='white').grid(
            row=1, column=0, sticky='e', pady=10, padx=(0, 10))

        audit_client_number_var = tk.StringVar()
        if client_number:
            audit_client_number_var.set(client_number)
        number_entry = ttk.Entry(form_frame, textvariable=audit_client_number_var, width=30, font=('Segoe UI', 10))
        number_entry.grid(row=1, column=1, sticky='w', pady=10)
        if client_number:
            number_entry.config(state='readonly')

        # Auto-fill client number when name changes
        def on_name_change(*args):
            name = audit_client_name_var.get().strip()
            if name and not audit_client_number_var.get().strip():
                clients = self.db.get_all_clients()
                for client in clients:
                    if client['client_name'] == name:
                        audit_client_number_var.set(client['client_number'])
                        break

        name_entry.bind('<FocusOut>', lambda e: on_name_change())

        # Material received date
        tk.Label(form_frame, text="מועד קבלת חומר:", font=('Segoe UI', 10), bg='white').grid(
            row=2, column=0, sticky='e', pady=10, padx=(0, 10))

        material_date = DateEntry(form_frame, width=27, background='#3498db',
                                  foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                  date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        material_date.grid(row=2, column=1, sticky='w', pady=10)
        material_date.delete(0, tk.END)  # Clear default date

        # Draft sent date
        tk.Label(form_frame, text="מועד שליחת טיוטה:", font=('Segoe UI', 10), bg='white').grid(
            row=3, column=0, sticky='e', pady=10, padx=(0, 10))

        draft_date = DateEntry(form_frame, width=27, background='#3498db',
                               foreground='white', borderwidth=2, font=('Segoe UI', 10),
                               date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        draft_date.grid(row=3, column=1, sticky='w', pady=10)
        draft_date.delete(0, tk.END)  # Clear default date

        # Report signed date
        tk.Label(form_frame, text="מועד חתימה על דוח:", font=('Segoe UI', 10), bg='white').grid(
            row=4, column=0, sticky='e', pady=10, padx=(0, 10))

        signed_date = DateEntry(form_frame, width=27, background='#3498db',
                                foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        signed_date.grid(row=4, column=1, sticky='w', pady=10)
        signed_date.delete(0, tk.END)  # Clear default date

        # Notes field
        tk.Label(form_frame, text="הערות:", font=('Segoe UI', 10), bg='white').grid(
            row=5, column=0, sticky='ne', pady=10, padx=(0, 10))

        notes_text = tk.Text(form_frame, height=3, width=30, font=('Segoe UI', 10))
        notes_text.grid(row=5, column=1, sticky='w', pady=10)

        # Load existing data if editing
        if edit_mode and audit_id:
            record = self.db.get_audit_tracking_by_id(audit_id)
            if record:
                audit_client_name_var.set(record['client_name'])
                audit_client_number_var.set(record['client_number'])
                if record.get('material_received_date'):
                    try:
                        date_obj = datetime.strptime(record['material_received_date'], '%Y-%m-%d')
                        material_date.set_date(date_obj)
                    except:
                        pass
                if record.get('draft_sent_date'):
                    try:
                        date_obj = datetime.strptime(record['draft_sent_date'], '%Y-%m-%d')
                        draft_date.set_date(date_obj)
                    except:
                        pass
                if record.get('report_signed_date'):
                    try:
                        date_obj = datetime.strptime(record['report_signed_date'], '%Y-%m-%d')
                        signed_date.set_date(date_obj)
                    except:
                        pass
                if record.get('notes'):
                    notes_text.insert('1.0', record['notes'])

        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_audit():
            client_name = audit_client_name_var.get().strip()
            client_number = audit_client_number_var.get().strip()

            if not client_name:
                messagebox.showwarning("אזהרה", "יש להזין שם לקוח")
                return
            if not client_number:
                messagebox.showwarning("אזהרה", "יש להזין מספר תיק")
                return

            # Get dates - format as YYYY-MM-DD for database
            material_received = None
            draft_sent = None
            report_signed = None

            try:
                if material_date.get():
                    material_received = material_date.get_date().strftime('%Y-%m-%d')
            except:
                pass

            try:
                if draft_date.get():
                    draft_sent = draft_date.get_date().strftime('%Y-%m-%d')
            except:
                pass

            try:
                if signed_date.get():
                    report_signed = signed_date.get_date().strftime('%Y-%m-%d')
            except:
                pass

            notes = notes_text.get('1.0', tk.END).strip()

            if edit_mode and audit_id:
                # Update existing record
                success = self.db.update_audit_tracking(
                    audit_id, client_name, client_number,
                    material_received, draft_sent, report_signed, notes
                )
                if success:
                    messagebox.showinfo("הצלחה", "הרשומה עודכנה בהצלחה!")
                else:
                    messagebox.showerror("שגיאה", "לא ניתן לעדכן את הרשומה")
            else:
                # Add new record
                self.db.add_audit_tracking(
                    client_name, client_number,
                    material_received, draft_sent, report_signed, notes
                )
                messagebox.showinfo("הצלחה", f"מעקב ביקורת עבור '{client_name}' נוסף בהצלחה!")

            self.load_audit_tracking()
            # Also refresh active audit tab
            if hasattr(self, 'active_audit_tree'):
                self.load_active_audit()
            dialog.destroy()

        save_btn = tk.Button(btn_frame, text="שמור", command=save_audit,
                            font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                            padx=20, pady=5, cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=10)

        cancel_btn = tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                              font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                              padx=20, pady=5, cursor='hand2')
        cancel_btn.pack(side=tk.RIGHT, padx=10)

    def create_active_audit_tab(self):
        """Create tab for active audit tracking (clients with material received)"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="מעקב ביקורת בפעולה")

        # Top frame with buttons
        top_frame = tk.Frame(tab, bg='white')
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        # Edit audit button
        edit_btn = tk.Button(top_frame,
                             text="ערוך מעקב",
                             command=self.edit_active_audit,
                             font=('Segoe UI', 10, 'bold'),
                             bg='#3498db',
                             fg='white',
                             padx=15,
                             pady=5,
                             cursor='hand2')
        edit_btn.pack(side=tk.RIGHT, padx=5)

        # Export to Excel button
        export_btn = tk.Button(top_frame,
                               text="ייצא לאקסל",
                               command=self.export_active_audit_to_excel,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#9b59b6',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        export_btn.pack(side=tk.RIGHT, padx=5)

        # Count label
        self.active_audit_count_label = tk.Label(top_frame, text="סה\"כ: 0 רשומות",
                                                  font=('Segoe UI', 10), bg='white')
        self.active_audit_count_label.pack(side=tk.LEFT, padx=10)

        # Treeview for active audit records
        tree_frame = tk.Frame(tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Scrollbars
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        columns = ('category', 'client_name', 'client_number', 'status', 'material_received', 'draft_sent', 'report_signed', 'notes')
        self.active_audit_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                               yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.config(command=self.active_audit_tree.yview)
        x_scroll.config(command=self.active_audit_tree.xview)

        # Define columns
        self.active_audit_tree.heading('category', text='קטגוריה')
        self.active_audit_tree.heading('client_name', text='שם לקוח')
        self.active_audit_tree.heading('client_number', text='מספר תיק')
        self.active_audit_tree.heading('status', text='סטטוס')
        self.active_audit_tree.heading('material_received', text='קבלת חומר')
        self.active_audit_tree.heading('draft_sent', text='שליחת טיוטה')
        self.active_audit_tree.heading('report_signed', text='חתימה על דוח')
        self.active_audit_tree.heading('notes', text='הערות')

        self.active_audit_tree.column('category', width=150, anchor='e')
        self.active_audit_tree.column('client_name', width=200, anchor='e')
        self.active_audit_tree.column('client_number', width=100, anchor='center')
        self.active_audit_tree.column('status', width=120, anchor='center')
        self.active_audit_tree.column('material_received', width=120, anchor='center')
        self.active_audit_tree.column('draft_sent', width=120, anchor='center')
        self.active_audit_tree.column('report_signed', width=120, anchor='center')
        self.active_audit_tree.column('notes', width=200, anchor='e')

        # Configure tags for status colors
        self.active_audit_tree.tag_configure('material_received', background='#ffffcc')  # Light yellow
        self.active_audit_tree.tag_configure('draft_sent', background='#cce5ff')  # Light blue
        self.active_audit_tree.tag_configure('completed', background='#ccffcc')  # Light green
        # Delay warnings - more prominent colors with bold font
        self.active_audit_tree.tag_configure('delay_warning', background='#FFA500', foreground='black', font=('Segoe UI', 10, 'bold'))  # Orange - 7+ days
        self.active_audit_tree.tag_configure('delay_critical', background='#FF0000', foreground='white', font=('Segoe UI', 10, 'bold'))  # Bright Red - 14+ days

        # Pack treeview and scrollbars
        y_scroll.pack(side=tk.LEFT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.active_audit_tree.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Bind double-click to edit
        self.active_audit_tree.bind('<Double-1>', lambda e: self.edit_active_audit())

        # Load data
        self.load_active_audit()

    def load_active_audit(self):
        """Load only clients with material received (active audits)"""
        # Clear existing items
        for item in self.active_audit_tree.get_children():
            self.active_audit_tree.delete(item)

        # Get all audit records that have material_received_date
        audit_records = self.db.get_all_audit_tracking()

        # Get clients info for category lookup
        all_clients = self.db.get_all_clients()
        client_lookup = {c['client_number']: c for c in all_clients}

        # Counters
        in_progress_count = 0
        completed_count = 0

        for record in audit_records:
            # Only show records that have material received
            if not record.get('material_received_date'):
                continue

            material_date_raw = record.get('material_received_date')
            draft_date_raw = record.get('draft_sent_date')
            signed_date_raw = record.get('report_signed_date')

            material_date = self.format_date_display(material_date_raw)
            draft_date = self.format_date_display(draft_date_raw)
            signed_date = self.format_date_display(signed_date_raw)
            notes = record.get('notes') or ''
            audit_id = str(record['id'])

            # Get category from clients
            client_info = client_lookup.get(record['client_number'], {})
            category = client_info.get('category', '')

            # Determine status
            if signed_date:
                status = 'הושלם'
                tag = 'completed'
                completed_count += 1
            elif draft_date:
                status = 'נשלחה טיוטה'
                tag = 'draft_sent'
                in_progress_count += 1
            else:
                status = 'התקבל חומר'
                tag = 'material_received'
                in_progress_count += 1

            # Check for delay
            delay_tag = None
            if material_date_raw and not draft_date_raw:
                try:
                    material_date_obj = datetime.strptime(material_date_raw, '%Y-%m-%d')
                    days_passed = (datetime.now() - material_date_obj).days
                    if days_passed >= 14:
                        delay_tag = 'delay_critical'
                    elif days_passed >= 7:
                        delay_tag = 'delay_warning'
                except:
                    pass

            # Build tags list
            tags_list = [audit_id, tag]
            if delay_tag:
                tags_list.append(delay_tag)

            self.active_audit_tree.insert('', tk.END, values=(
                category,
                record['client_name'],
                record['client_number'],
                status,
                material_date,
                draft_date,
                signed_date,
                notes
            ), tags=tuple(tags_list))

        # Update count
        total = in_progress_count + completed_count
        self.active_audit_count_label.config(
            text=f"סה\"כ: {total} בפעולה | בתהליך: {in_progress_count} | הושלם: {completed_count}"
        )

    def edit_active_audit(self):
        """Edit the selected active audit record"""
        selection = self.active_audit_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה לעריכה")
            return

        item = self.active_audit_tree.item(selection[0])
        tags = item['tags']
        values = item['values']

        client_name = values[1]
        client_number = values[2]
        audit_id = int(tags[0])

        self.show_audit_dialog(edit_mode=True, audit_id=audit_id, client_name=client_name, client_number=client_number)

    def export_active_audit_to_excel(self):
        """Export active audit tracking data to Excel file"""
        filename = filedialog.asksaveasfilename(
            title="שמור קובץ אקסל",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"מעקב_ביקורת_בפעולה_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Get all data from treeview
            data = []
            for item in self.active_audit_tree.get_children():
                values = self.active_audit_tree.item(item)['values']
                data.append({
                    'קטגוריה': values[0],
                    'שם לקוח': values[1],
                    'מספר תיק': values[2],
                    'סטטוס': values[3],
                    'קבלת חומר': values[4],
                    'שליחת טיוטה': values[5],
                    'חתימה על דוח': values[6],
                    'הערות': values[7]
                })

            df = pd.DataFrame(data)

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='מעקב ביקורת בפעולה')

                workbook = writer.book
                worksheet = writer.sheets['מעקב ביקורת בפעולה']

                column_widths = {
                    'A': 20, 'B': 35, 'C': 12, 'D': 15,
                    'E': 15, 'F': 15, 'G': 15, 'H': 30
                }

                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width

                worksheet.sheet_view.rightToLeft = True

            messagebox.showinfo("הצלחה", f"הקובץ נשמר בהצלחה:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא לאקסל:\n{str(e)}")

    # ============ Tax Tracking Tab ============

    def create_tax_tracking_tab(self):
        """Create tab for tax report tracking"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="מעקב מס")

        # Top frame with buttons
        top_frame = tk.Frame(tab, bg='white')
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        # Edit tax record button
        edit_btn = tk.Button(top_frame,
                             text="ערוך מעקב",
                             command=self.edit_selected_tax,
                             font=('Segoe UI', 10, 'bold'),
                             bg='#3498db',
                             fg='white',
                             padx=15,
                             pady=5,
                             cursor='hand2')
        edit_btn.pack(side=tk.RIGHT, padx=5)

        # Add tax record button
        add_btn = tk.Button(top_frame,
                            text="הוסף מעקב חדש",
                            command=self.show_add_tax_dialog,
                            font=('Segoe UI', 10, 'bold'),
                            bg='#27ae60',
                            fg='white',
                            padx=15,
                            pady=5,
                            cursor='hand2')
        add_btn.pack(side=tk.RIGHT, padx=5)

        # Delete tax record button
        delete_btn = tk.Button(top_frame,
                               text="מחק",
                               command=self.delete_selected_tax,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#e74c3c',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        delete_btn.pack(side=tk.RIGHT, padx=5)

        # Export to Excel button
        export_btn = tk.Button(top_frame,
                               text="ייצא לאקסל",
                               command=self.export_tax_to_excel,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#9b59b6',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        export_btn.pack(side=tk.RIGHT, padx=5)

        # Clear sort button
        clear_sort_btn = tk.Button(top_frame,
                                   text="אפס מיון",
                                   command=self.clear_tax_sort,
                                   font=('Segoe UI', 10, 'bold'),
                                   bg='#95a5a6',
                                   fg='white',
                                   padx=15,
                                   pady=5,
                                   cursor='hand2')
        clear_sort_btn.pack(side=tk.RIGHT, padx=5)

        # Clear filter button
        clear_filter_btn = tk.Button(top_frame,
                                     text="אפס סינון",
                                     command=self.clear_tax_filter,
                                     font=('Segoe UI', 10, 'bold'),
                                     bg='#e67e22',
                                     fg='white',
                                     padx=15,
                                     pady=5,
                                     cursor='hand2')
        clear_filter_btn.pack(side=tk.RIGHT, padx=5)

        # Count label
        self.tax_count_label = tk.Label(top_frame, text="סה\"כ: 0 רשומות",
                                        font=('Segoe UI', 10), bg='white')
        self.tax_count_label.pack(side=tk.LEFT, padx=10)

        # Filter frame
        filter_frame = tk.Frame(tab, bg='#f5f5f5')
        filter_frame.pack(fill=tk.X, padx=10, pady=(0, 5))

        # Filter label
        tk.Label(filter_frame, text="סינון:", font=('Segoe UI', 10, 'bold'), bg='#f5f5f5').pack(side=tk.RIGHT, padx=5)

        # Initialize filter tracking
        self.tax_filters = {}  # {column: value}
        self.tax_filter_combos = {}

        # Column display names for filters
        filter_columns = [
            ('category', 'קטגוריה'),
            ('received_from_employee', 'התקבל מעובד'),
            ('financial_report_signed', 'דוח כספי חתום'),
            ('keren', 'קרן'),
            ('sent_to_silvia', 'הועבר לסילביה'),
            ('section_62_signed', 'סעיף 62 חתום'),
            ('sent_to_sigal', 'עבר לסיגל')
        ]

        for col, display_name in filter_columns:
            frame = tk.Frame(filter_frame, bg='#f5f5f5')
            frame.pack(side=tk.RIGHT, padx=5)
            tk.Label(frame, text=f"{display_name}:", font=('Segoe UI', 9), bg='#f5f5f5').pack(side=tk.RIGHT)
            combo = ttk.Combobox(frame, width=10, state='readonly', font=('Segoe UI', 9))
            combo.pack(side=tk.RIGHT, padx=2)
            combo.set('הכל')
            combo.bind('<<ComboboxSelected>>', lambda e, c=col: self.apply_tax_filter(c))
            self.tax_filter_combos[col] = combo

        # Active filters label
        self.tax_active_filters_label = tk.Label(filter_frame, text="", font=('Segoe UI', 9), bg='#f5f5f5', fg='#e74c3c')
        self.tax_active_filters_label.pack(side=tk.LEFT, padx=10)

        # Treeview for tax records
        tree_frame = tk.Frame(tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Scrollbars
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        columns = ('category', 'client_name', 'client_number', 'received_from_employee',
                   'financial_report_signed', 'keren', 'sent_to_silvia', 'sent_for_signature',
                   'received_signed', 'section_62_signed', 'sent_to_sigal', 'notes')
        self.tax_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                     yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.config(command=self.tax_tree.yview)
        x_scroll.config(command=self.tax_tree.xview)

        # Initialize sort tracking for multi-level sorting
        self.tax_sort_keys = []  # List of (column, reverse) tuples for multi-level sort

        # Column display names
        self.tax_column_names = {
            'category': 'קטגוריה',
            'client_name': 'שם לקוח',
            'client_number': 'מספר תיק',
            'received_from_employee': 'התקבל מעובד',
            'financial_report_signed': 'דוח כספי חתום',
            'keren': 'קרן',
            'sent_to_silvia': 'הועבר לסילביה',
            'sent_for_signature': 'נשלח לחתימת לקוח',
            'received_signed': 'התקבל חתום מלקוח',
            'section_62_signed': 'סעיף 62 חתום',
            'sent_to_sigal': 'עבר לסיגל',
            'notes': 'הערות'
        }

        # Define columns with sort command
        for col in columns:
            self.tax_tree.heading(col, text=self.tax_column_names[col],
                                  command=lambda c=col: self.sort_tax_tree(c))

        self.tax_tree.column('category', width=120, anchor='e')
        self.tax_tree.column('client_name', width=180, anchor='e')
        self.tax_tree.column('client_number', width=80, anchor='center')
        self.tax_tree.column('received_from_employee', width=90, anchor='center')
        self.tax_tree.column('financial_report_signed', width=100, anchor='center')
        self.tax_tree.column('keren', width=60, anchor='center')
        self.tax_tree.column('sent_to_silvia', width=100, anchor='center')
        self.tax_tree.column('sent_for_signature', width=120, anchor='center')
        self.tax_tree.column('received_signed', width=130, anchor='center')
        self.tax_tree.column('section_62_signed', width=100, anchor='center')
        self.tax_tree.column('sent_to_sigal', width=80, anchor='center')
        self.tax_tree.column('notes', width=150, anchor='e')

        # Configure tags for status colors
        self.tax_tree.tag_configure('completed', background='#ccffcc')  # Light green - all done
        self.tax_tree.tag_configure('in_progress', background='#fff3cd')  # Light yellow - partially done
        self.tax_tree.tag_configure('not_started', background='#ffffff')  # White - not started

        # Pack treeview and scrollbars
        y_scroll.pack(side=tk.LEFT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.tax_tree.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Bind double-click to edit
        self.tax_tree.bind('<Double-1>', lambda e: self.edit_selected_tax())

        # Load data
        self.load_tax_tracking()

    def load_tax_tracking(self):
        """Load tax tracking data into treeview"""
        # Clear existing items
        for item in self.tax_tree.get_children():
            self.tax_tree.delete(item)

        # Get all clients
        all_clients = self.db.get_all_clients()

        # Get existing tax tracking records
        tax_records = self.db.get_all_tax_tracking()
        tax_lookup = {r['client_number']: r for r in tax_records}

        # Collect unique values for filter dropdowns
        categories = set()
        received_from_employee_vals = set()
        financial_report_signed_vals = set()
        keren_vals = set()
        sent_to_silvia_vals = set()
        section_62_signed_vals = set()
        sent_to_sigal_vals = set()

        count = 0
        completed_count = 0
        in_progress_count = 0
        filtered_count = 0

        for client in all_clients:
            client_number = client['client_number']
            tax_record = tax_lookup.get(client_number, {})

            # Get values from tax record or defaults
            category = client['category']
            received_from_employee = tax_record.get('received_from_employee', 'לא')
            financial_report_signed = tax_record.get('financial_report_signed', 'לא')
            keren = tax_record.get('keren', 'לא')
            sent_to_silvia = tax_record.get('sent_to_silvia', 'לא')
            sent_for_signature = tax_record.get('sent_for_client_signature_date', '')
            received_signed = tax_record.get('received_signed_from_client_date', '')
            section_62_signed = tax_record.get('section_62_signed', 'לא')
            sent_to_sigal = tax_record.get('sent_to_sigal', 'לא')
            notes = tax_record.get('notes', '') or ''

            # Collect unique values for filters
            categories.add(category)
            received_from_employee_vals.add(received_from_employee)
            financial_report_signed_vals.add(financial_report_signed)
            keren_vals.add(keren)
            sent_to_silvia_vals.add(sent_to_silvia)
            section_62_signed_vals.add(section_62_signed)
            sent_to_sigal_vals.add(sent_to_sigal)

            # Apply filters
            if hasattr(self, 'tax_filters') and self.tax_filters:
                skip = False
                for filter_col, filter_val in self.tax_filters.items():
                    if filter_val and filter_val != 'הכל':
                        if filter_col == 'category' and category != filter_val:
                            skip = True
                            break
                        elif filter_col == 'received_from_employee' and received_from_employee != filter_val:
                            skip = True
                            break
                        elif filter_col == 'financial_report_signed' and financial_report_signed != filter_val:
                            skip = True
                            break
                        elif filter_col == 'keren' and keren != filter_val:
                            skip = True
                            break
                        elif filter_col == 'sent_to_silvia' and sent_to_silvia != filter_val:
                            skip = True
                            break
                        elif filter_col == 'section_62_signed' and section_62_signed != filter_val:
                            skip = True
                            break
                        elif filter_col == 'sent_to_sigal' and sent_to_sigal != filter_val:
                            skip = True
                            break
                if skip:
                    continue

            filtered_count += 1

            # Format dates for display
            if sent_for_signature:
                try:
                    sent_for_signature = datetime.strptime(sent_for_signature, '%Y-%m-%d').strftime('%d/%m/%Y')
                except:
                    pass
            if received_signed:
                try:
                    received_signed = datetime.strptime(received_signed, '%Y-%m-%d').strftime('%d/%m/%Y')
                except:
                    pass

            # Determine status tag
            tax_id = str(tax_record.get('id', ''))

            # Count 'כן' values to determine progress
            yes_count = sum([
                1 if received_from_employee == 'כן' else 0,
                1 if financial_report_signed == 'כן' else 0,
                1 if keren == 'כן' else 0,
                1 if sent_to_silvia == 'כן' else 0,
                1 if section_62_signed == 'כן' else 0,
                1 if sent_to_sigal == 'כן' else 0
            ])

            if sent_to_sigal == 'כן':
                tag = 'completed'
                completed_count += 1
            elif yes_count > 0:
                tag = 'in_progress'
                in_progress_count += 1
            else:
                tag = 'not_started'

            self.tax_tree.insert('', tk.END, values=(
                category,
                client['client_name'],
                client_number,
                received_from_employee,
                financial_report_signed,
                keren,
                sent_to_silvia,
                sent_for_signature,
                received_signed,
                section_62_signed,
                sent_to_sigal,
                notes
            ), tags=(tax_id, tag))

            count += 1

        # Update filter dropdowns with unique values
        if hasattr(self, 'tax_filter_combos'):
            self.tax_filter_combos['category']['values'] = ['הכל'] + sorted(list(categories))
            self.tax_filter_combos['received_from_employee']['values'] = ['הכל'] + sorted(list(received_from_employee_vals))
            self.tax_filter_combos['financial_report_signed']['values'] = ['הכל'] + sorted(list(financial_report_signed_vals))
            self.tax_filter_combos['keren']['values'] = ['הכל'] + sorted(list(keren_vals))
            self.tax_filter_combos['sent_to_silvia']['values'] = ['הכל'] + sorted(list(sent_to_silvia_vals))
            self.tax_filter_combos['section_62_signed']['values'] = ['הכל'] + sorted(list(section_62_signed_vals))
            self.tax_filter_combos['sent_to_sigal']['values'] = ['הכל'] + sorted(list(sent_to_sigal_vals))

        # Update count label
        total_clients = len(all_clients)
        if hasattr(self, 'tax_filters') and any(v and v != 'הכל' for v in self.tax_filters.values()):
            self.tax_count_label.config(
                text=f"מוצג: {count} מתוך {total_clients} | הושלם: {completed_count} | בתהליך: {in_progress_count}"
            )
        else:
            self.tax_count_label.config(
                text=f"סה\"כ: {count} | הושלם: {completed_count} | בתהליך: {in_progress_count}"
            )

        # Update active filters label
        if hasattr(self, 'tax_active_filters_label'):
            active = []
            filter_names = {
                'category': 'קטגוריה',
                'received_from_employee': 'התקבל מעובד',
                'financial_report_signed': 'דוח כספי חתום',
                'keren': 'קרן',
                'sent_to_silvia': 'הועבר לסילביה',
                'section_62_signed': 'סעיף 62 חתום',
                'sent_to_sigal': 'עבר לסיגל'
            }
            if hasattr(self, 'tax_filters'):
                for col, val in self.tax_filters.items():
                    if val and val != 'הכל':
                        active.append(f"{filter_names.get(col, col)}={val}")
            if active:
                self.tax_active_filters_label.config(text=f"סינון פעיל: {', '.join(active)}")
            else:
                self.tax_active_filters_label.config(text="")

    def apply_tax_filter(self, col):
        """Apply filter for a specific column"""
        if col in self.tax_filter_combos:
            value = self.tax_filter_combos[col].get()
            self.tax_filters[col] = value
            self.load_tax_tracking()

    def clear_tax_filter(self):
        """Clear all filters and reset to show all records"""
        self.tax_filters = {}
        for combo in self.tax_filter_combos.values():
            combo.set('הכל')
        self.load_tax_tracking()

    def sort_tax_tree(self, col):
        """Sort tax tree by column with multi-level sorting support"""
        columns = ('category', 'client_name', 'client_number', 'received_from_employee',
                   'financial_report_signed', 'keren', 'sent_to_silvia', 'sent_for_signature',
                   'received_signed', 'section_62_signed', 'sent_to_sigal', 'notes')
        col_index = columns.index(col)

        # Check if this column is already in sort keys
        existing_index = None
        for i, (c, r) in enumerate(self.tax_sort_keys):
            if c == col:
                existing_index = i
                break

        if existing_index is not None:
            # Column already in sort
            old_col, old_reverse = self.tax_sort_keys[existing_index]
            if old_reverse:
                # Already reversed - remove this sort key (third click)
                self.tax_sort_keys.pop(existing_index)
            else:
                # First click was ascending - toggle to descending
                self.tax_sort_keys[existing_index] = (col, True)
        else:
            # New column - add to sort keys (max 3 levels)
            if len(self.tax_sort_keys) >= 3:
                self.tax_sort_keys.pop(0)  # Remove oldest sort key
            self.tax_sort_keys.append((col, False))

        # If no sort keys left, reload original order
        if not self.tax_sort_keys:
            self.load_tax_tracking()
            return

        # Get all items with their values and tags
        items = []
        for item in self.tax_tree.get_children():
            values = self.tax_tree.item(item)['values']
            tags = self.tax_tree.item(item)['tags']
            items.append((values, tags))

        # Sort items by all sort keys (primary, secondary, tertiary)
        def sort_key(item):
            values = item[0]
            key = []
            for sort_col, reverse in self.tax_sort_keys:
                idx = columns.index(sort_col)
                val = values[idx] if idx < len(values) else ''
                # Handle None values
                if val is None:
                    val = ''
                # Convert to string for consistent sorting
                val = str(val)
                # For reverse sort, we'll handle it in the sorted() call
                key.append(val)
            return key

        # Sort with multi-level support
        # We need to sort in reverse order of sort keys for proper multi-level sorting
        sorted_items = items
        for i in range(len(self.tax_sort_keys) - 1, -1, -1):
            sort_col, reverse = self.tax_sort_keys[i]
            idx = columns.index(sort_col)
            sorted_items = sorted(sorted_items,
                                  key=lambda x: str(x[0][idx] if idx < len(x[0]) and x[0][idx] is not None else ''),
                                  reverse=reverse)

        # Clear and repopulate tree
        for item in self.tax_tree.get_children():
            self.tax_tree.delete(item)

        for values, tags in sorted_items:
            self.tax_tree.insert('', tk.END, values=values, tags=tags)

        # Update column headers to show sort indicators
        for c in columns:
            indicator = ''
            for i, (sort_col, reverse) in enumerate(self.tax_sort_keys):
                if sort_col == c:
                    arrow = '▼' if reverse else '▲'
                    level = str(i + 1) if len(self.tax_sort_keys) > 1 else ''
                    indicator = f' {arrow}{level}'
                    break
            self.tax_tree.heading(c, text=self.tax_column_names[c] + indicator)

    def clear_tax_sort(self):
        """Clear all sort keys and reset to default order"""
        self.tax_sort_keys = []
        self.load_tax_tracking()

    def edit_selected_tax(self):
        """Edit the selected tax record"""
        selection = self.tax_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה לעריכה")
            return

        item = self.tax_tree.item(selection[0])
        values = item['values']
        tags = item['tags']

        client_name = values[1]
        client_number = values[2]
        tax_id = int(tags[0]) if tags[0] else None

        self.show_tax_dialog(edit_mode=True, tax_id=tax_id, client_name=client_name, client_number=client_number)

    def show_add_tax_dialog(self):
        """Show dialog for adding a new tax tracking record"""
        selection = self.tax_tree.selection()
        if selection:
            item = self.tax_tree.item(selection[0])
            values = item['values']
            client_name = values[1]
            client_number = values[2]
            self.show_tax_dialog(edit_mode=False, client_name=client_name, client_number=client_number)
        else:
            self.show_tax_dialog(edit_mode=False)

    def delete_selected_tax(self):
        """Delete the selected tax record"""
        selection = self.tax_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה למחיקה")
            return

        item = self.tax_tree.item(selection[0])
        tags = item['tags']
        values = item['values']
        client_name = values[1]

        tax_id = int(tags[0]) if tags[0] else None

        if not tax_id:
            messagebox.showwarning("אזהרה", "אין רשומת מעקב מס עבור לקוח זה")
            return

        if messagebox.askyesno("אישור מחיקה", f"האם אתה בטוח שברצונך למחוק את מעקב המס עבור '{client_name}'?"):
            success = self.db.delete_tax_tracking(tax_id)
            if success:
                messagebox.showinfo("הצלחה", "הרשומה נמחקה בהצלחה!")
                self.load_tax_tracking()
            else:
                messagebox.showerror("שגיאה", "לא ניתן למחוק את הרשומה")

    def show_tax_dialog(self, edit_mode=False, tax_id=None, client_name=None, client_number=None):
        """Show dialog for adding/editing tax tracking"""
        dialog = tk.Toplevel(self.root)
        dialog.title("עריכת מעקב מס" if edit_mode else "הוספת מעקב מס")
        dialog.geometry("550x600")
        dialog.configure(bg='white')
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # Center the dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - dialog.winfo_width()) // 2
        y = (dialog.winfo_screenheight() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        title_text = "עריכת מעקב מס" if edit_mode else "הוספת מעקב מס"
        title_label = tk.Label(dialog, text=title_text, font=('Segoe UI', 14, 'bold'),
                               bg='white', fg='#2c3e50')
        title_label.pack(pady=15)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(fill=tk.BOTH, expand=True, padx=30)

        row = 0

        # Client name field (read-only if pre-filled)
        tk.Label(form_frame, text="שם לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))

        tax_client_name_var = tk.StringVar()
        if client_name:
            tax_client_name_var.set(client_name)
        name_entry = ttk.Entry(form_frame, textvariable=tax_client_name_var, width=30, font=('Segoe UI', 10))
        name_entry.grid(row=row, column=1, sticky='w', pady=8)
        if client_name:
            name_entry.config(state='readonly')
        row += 1

        # Client number field (read-only if pre-filled)
        tk.Label(form_frame, text="מספר תיק:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))

        tax_client_number_var = tk.StringVar()
        if client_number:
            tax_client_number_var.set(client_number)
        number_entry = ttk.Entry(form_frame, textvariable=tax_client_number_var, width=30, font=('Segoe UI', 10))
        number_entry.grid(row=row, column=1, sticky='w', pady=8)
        if client_number:
            number_entry.config(state='readonly')
        row += 1

        # Yes/No combobox options
        yes_no_options = ['לא', 'כן']

        # התקבל מעובד
        tk.Label(form_frame, text="התקבל מעובד:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        received_from_employee_var = tk.StringVar(value='לא')
        received_from_employee_combo = ttk.Combobox(form_frame, textvariable=received_from_employee_var,
                                                    values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        received_from_employee_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # דוח כספי חתום
        tk.Label(form_frame, text="דוח כספי חתום:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        financial_report_signed_var = tk.StringVar(value='לא')
        financial_report_signed_combo = ttk.Combobox(form_frame, textvariable=financial_report_signed_var,
                                                     values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        financial_report_signed_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # קרן
        tk.Label(form_frame, text="קרן:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        keren_var = tk.StringVar(value='לא')
        keren_combo = ttk.Combobox(form_frame, textvariable=keren_var,
                                   values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        keren_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # הועבר לסילביה
        tk.Label(form_frame, text="הועבר לסילביה:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        sent_to_silvia_var = tk.StringVar(value='לא')
        sent_to_silvia_combo = ttk.Combobox(form_frame, textvariable=sent_to_silvia_var,
                                            values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        sent_to_silvia_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # נשלח לחתימת לקוח - תאריך
        tk.Label(form_frame, text="נשלח לחתימת לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        sent_for_signature_date = DateEntry(form_frame, width=27, background='#3498db',
                                            foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                            date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        sent_for_signature_date.grid(row=row, column=1, sticky='w', pady=8)
        sent_for_signature_date.delete(0, tk.END)
        row += 1

        # התקבל חתום מלקוח - תאריך
        tk.Label(form_frame, text="התקבל חתום מלקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        received_signed_date = DateEntry(form_frame, width=27, background='#3498db',
                                         foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                         date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        received_signed_date.grid(row=row, column=1, sticky='w', pady=8)
        received_signed_date.delete(0, tk.END)
        row += 1

        # סעיף 62 חתום
        tk.Label(form_frame, text="סעיף 62 חתום:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        section_62_signed_var = tk.StringVar(value='לא')
        section_62_signed_combo = ttk.Combobox(form_frame, textvariable=section_62_signed_var,
                                               values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        section_62_signed_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # עבר לסיגל
        tk.Label(form_frame, text="עבר לסיגל:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        sent_to_sigal_var = tk.StringVar(value='לא')
        sent_to_sigal_combo = ttk.Combobox(form_frame, textvariable=sent_to_sigal_var,
                                           values=yes_no_options, state='readonly', width=27, font=('Segoe UI', 10))
        sent_to_sigal_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # הערות
        tk.Label(form_frame, text="הערות:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='ne', pady=8, padx=(0, 10))
        notes_text = tk.Text(form_frame, height=3, width=30, font=('Segoe UI', 10))
        notes_text.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # Load existing data if editing or if record exists for client
        record = None
        if tax_id:
            record = self.db.get_tax_tracking_by_id(tax_id)
        elif client_number:
            record = self.db.get_tax_tracking_by_client(client_number)

        if record:
            tax_id = record['id']  # Update tax_id in case we found by client_number
            tax_client_name_var.set(record['client_name'])
            tax_client_number_var.set(record['client_number'])
            received_from_employee_var.set(record.get('received_from_employee', 'לא'))
            financial_report_signed_var.set(record.get('financial_report_signed', 'לא'))
            keren_var.set(record.get('keren', 'לא'))
            sent_to_silvia_var.set(record.get('sent_to_silvia', 'לא'))

            if record.get('sent_for_client_signature_date'):
                try:
                    date_obj = datetime.strptime(record['sent_for_client_signature_date'], '%Y-%m-%d')
                    sent_for_signature_date.set_date(date_obj)
                except:
                    pass

            if record.get('received_signed_from_client_date'):
                try:
                    date_obj = datetime.strptime(record['received_signed_from_client_date'], '%Y-%m-%d')
                    received_signed_date.set_date(date_obj)
                except:
                    pass

            section_62_signed_var.set(record.get('section_62_signed', 'לא'))
            sent_to_sigal_var.set(record.get('sent_to_sigal', 'לא'))

            if record.get('notes'):
                notes_text.insert('1.0', record['notes'])

        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_tax():
            c_name = tax_client_name_var.get().strip()
            c_number = tax_client_number_var.get().strip()

            if not c_name:
                messagebox.showwarning("אזהרה", "יש להזין שם לקוח")
                return
            if not c_number:
                messagebox.showwarning("אזהרה", "יש להזין מספר תיק")
                return

            # Get date values
            sent_for_sig = None
            received_sig = None

            try:
                if sent_for_signature_date.get():
                    sent_for_sig = sent_for_signature_date.get_date().strftime('%Y-%m-%d')
            except:
                pass

            try:
                if received_signed_date.get():
                    received_sig = received_signed_date.get_date().strftime('%Y-%m-%d')
            except:
                pass

            notes = notes_text.get('1.0', tk.END).strip()

            # Check if record exists
            existing = self.db.get_tax_tracking_by_client(c_number)

            if existing:
                # Update existing record
                success = self.db.update_tax_tracking(
                    existing['id'], c_name, c_number,
                    received_from_employee_var.get(),
                    financial_report_signed_var.get(),
                    keren_var.get(),
                    sent_to_silvia_var.get(),
                    sent_for_sig,
                    received_sig,
                    section_62_signed_var.get(),
                    sent_to_sigal_var.get(),
                    notes
                )
                if success:
                    messagebox.showinfo("הצלחה", "הרשומה עודכנה בהצלחה!")
                else:
                    messagebox.showerror("שגיאה", "לא ניתן לעדכן את הרשומה")
            else:
                # Add new record
                self.db.add_tax_tracking(
                    c_name, c_number,
                    received_from_employee_var.get(),
                    financial_report_signed_var.get(),
                    keren_var.get(),
                    sent_to_silvia_var.get(),
                    sent_for_sig,
                    received_sig,
                    section_62_signed_var.get(),
                    sent_to_sigal_var.get(),
                    notes
                )
                messagebox.showinfo("הצלחה", f"מעקב מס עבור '{c_name}' נוסף בהצלחה!")

            self.load_tax_tracking()
            dialog.destroy()

        save_btn = tk.Button(btn_frame, text="שמור", command=save_tax,
                            font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                            padx=20, pady=5, cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=10)

        cancel_btn = tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                              font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                              padx=20, pady=5, cursor='hand2')
        cancel_btn.pack(side=tk.RIGHT, padx=10)

    def export_tax_to_excel(self):
        """Export tax tracking data to Excel file"""
        filename = filedialog.asksaveasfilename(
            title="שמור קובץ אקסל",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"מעקב_מס_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Gather data from treeview
            data = []
            for item in self.tax_tree.get_children():
                values = self.tax_tree.item(item)['values']
                data.append({
                    'קטגוריה': values[0],
                    'שם לקוח': values[1],
                    'מספר תיק': values[2],
                    'התקבל מעובד': values[3],
                    'דוח כספי חתום': values[4],
                    'הועבר לסילביה': values[5],
                    'נשלח לחתימת לקוח': values[6],
                    'התקבל חתום מלקוח': values[7],
                    'סעיף 62 חתום': values[8],
                    'עבר לסיגל': values[9],
                    'הערות': values[10]
                })

            df = pd.DataFrame(data)

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='מעקב מס')

                workbook = writer.book
                worksheet = writer.sheets['מעקב מס']

                # Adjust column widths
                column_widths = {
                    'A': 15, 'B': 25, 'C': 12, 'D': 12, 'E': 15,
                    'F': 15, 'G': 18, 'H': 18, 'I': 15, 'J': 12, 'K': 20
                }
                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width

                # Set RTL direction
                worksheet.sheet_view.rightToLeft = True

            messagebox.showinfo("הצלחה", f"הקובץ נשמר בהצלחה:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא לאקסל:\n{str(e)}")

    # ============ Work Hours Tab ============

    def create_work_hours_tab(self):
        """Create tab for work hours tracking"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="שעות עבודה")

        # Top frame with buttons
        top_frame = tk.Frame(tab, bg='white')
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        # Add work hours button
        add_btn = tk.Button(top_frame,
                            text="דיווח שעות חדש",
                            command=self.show_work_hours_dialog,
                            font=('Segoe UI', 10, 'bold'),
                            bg='#27ae60',
                            fg='white',
                            padx=15,
                            pady=5,
                            cursor='hand2')
        add_btn.pack(side=tk.RIGHT, padx=5)

        # Edit work hours button
        edit_btn = tk.Button(top_frame,
                             text="ערוך",
                             command=self.edit_selected_work_hours,
                             font=('Segoe UI', 10, 'bold'),
                             bg='#3498db',
                             fg='white',
                             padx=15,
                             pady=5,
                             cursor='hand2')
        edit_btn.pack(side=tk.RIGHT, padx=5)

        # Delete work hours button
        delete_btn = tk.Button(top_frame,
                               text="מחק",
                               command=self.delete_selected_work_hours,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#e74c3c',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        delete_btn.pack(side=tk.RIGHT, padx=5)

        # Export to Excel button
        export_btn = tk.Button(top_frame,
                               text="ייצא לאקסל",
                               command=self.export_work_hours_to_excel,
                               font=('Segoe UI', 10, 'bold'),
                               bg='#9b59b6',
                               fg='white',
                               padx=15,
                               pady=5,
                               cursor='hand2')
        export_btn.pack(side=tk.RIGHT, padx=5)

        # Count and total hours label
        self.work_hours_count_label = tk.Label(top_frame, text="סה\"כ: 0 רשומות | 0 שעות",
                                               font=('Segoe UI', 10), bg='white')
        self.work_hours_count_label.pack(side=tk.LEFT, padx=10)

        # Filter frame
        filter_frame = tk.Frame(tab, bg='#f5f5f5')
        filter_frame.pack(fill=tk.X, padx=10, pady=(0, 5))

        # Date range filter
        tk.Label(filter_frame, text="מתאריך:", font=('Segoe UI', 9), bg='#f5f5f5').pack(side=tk.RIGHT, padx=5)
        self.work_hours_start_date = DateEntry(filter_frame, width=10, background='#3498db',
                                               foreground='white', borderwidth=2, font=('Segoe UI', 9),
                                               date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        self.work_hours_start_date.pack(side=tk.RIGHT, padx=2)

        tk.Label(filter_frame, text="עד תאריך:", font=('Segoe UI', 9), bg='#f5f5f5').pack(side=tk.RIGHT, padx=5)
        self.work_hours_end_date = DateEntry(filter_frame, width=10, background='#3498db',
                                             foreground='white', borderwidth=2, font=('Segoe UI', 9),
                                             date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        self.work_hours_end_date.pack(side=tk.RIGHT, padx=2)

        # Filter button
        filter_btn = tk.Button(filter_frame, text="סנן", command=self.filter_work_hours,
                               font=('Segoe UI', 9), bg='#3498db', fg='white', padx=10)
        filter_btn.pack(side=tk.RIGHT, padx=5)

        # Clear filter button
        clear_filter_btn = tk.Button(filter_frame, text="הצג הכל", command=self.load_work_hours,
                                     font=('Segoe UI', 9), bg='#95a5a6', fg='white', padx=10)
        clear_filter_btn.pack(side=tk.RIGHT, padx=5)

        # Treeview for work hours records
        tree_frame = tk.Frame(tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Scrollbars
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        columns = ('date', 'client_name', 'client_number', 'work_type', 'hours', 'minutes', 'total_time', 'notes')
        self.work_hours_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                            yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.config(command=self.work_hours_tree.yview)
        x_scroll.config(command=self.work_hours_tree.xview)

        # Define columns
        self.work_hours_tree.heading('date', text='תאריך')
        self.work_hours_tree.heading('client_name', text='שם לקוח')
        self.work_hours_tree.heading('client_number', text='מספר לקוח')
        self.work_hours_tree.heading('work_type', text='סוג עבודה')
        self.work_hours_tree.heading('hours', text='שעות')
        self.work_hours_tree.heading('minutes', text='דקות')
        self.work_hours_tree.heading('total_time', text='סה"כ זמן')
        self.work_hours_tree.heading('notes', text='הערות')

        self.work_hours_tree.column('date', width=100, anchor='center')
        self.work_hours_tree.column('client_name', width=180, anchor='e')
        self.work_hours_tree.column('client_number', width=100, anchor='center')
        self.work_hours_tree.column('work_type', width=120, anchor='center')
        self.work_hours_tree.column('hours', width=60, anchor='center')
        self.work_hours_tree.column('minutes', width=60, anchor='center')
        self.work_hours_tree.column('total_time', width=80, anchor='center')
        self.work_hours_tree.column('notes', width=200, anchor='e')

        # Pack treeview and scrollbars
        y_scroll.pack(side=tk.LEFT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.work_hours_tree.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Bind double-click to edit
        self.work_hours_tree.bind('<Double-1>', lambda e: self.edit_selected_work_hours())

        # Load data
        self.load_work_hours()

    def load_work_hours(self):
        """Load work hours data into treeview"""
        # Clear existing items
        for item in self.work_hours_tree.get_children():
            self.work_hours_tree.delete(item)

        # Get all work hours records
        records = self.db.get_all_work_hours()

        total_hours = 0
        total_minutes = 0

        # Group records by date for summaries
        date_totals = {}
        for record in records:
            date_key = record['date']
            if date_key not in date_totals:
                date_totals[date_key] = {'hours': 0, 'minutes': 0, 'records': []}
            date_totals[date_key]['hours'] += record.get('hours', 0) or 0
            date_totals[date_key]['minutes'] += record.get('minutes', 0) or 0
            date_totals[date_key]['records'].append(record)

        # Sort dates ascending (earliest first, latest last)
        sorted_dates = sorted(date_totals.keys(), reverse=False)

        for date_key in sorted_dates:
            date_data = date_totals[date_key]

            # Format date for display
            date_display = date_key
            try:
                date_display = datetime.strptime(date_key, '%Y-%m-%d').strftime('%d/%m/%Y')
            except:
                pass

            # Insert records for this date
            for record in date_data['records']:
                hours = record.get('hours', 0) or 0
                minutes = record.get('minutes', 0) or 0

                # Calculate total time display
                total_time = f"{hours}:{minutes:02d}"

                # Get work type display
                work_type = record.get('work_type', '')
                if work_type == 'אחר' and record.get('work_type_detail'):
                    work_type = f"אחר - {record['work_type_detail']}"

                self.work_hours_tree.insert('', tk.END, values=(
                    date_display,
                    record['client_name'],
                    record.get('client_number', ''),
                    work_type,
                    hours,
                    minutes,
                    total_time,
                    record.get('notes', '') or ''
                ), tags=(str(record['id']),))

                total_hours += hours
                total_minutes += minutes

            # Insert summary row for this date
            day_hours = date_data['hours']
            day_minutes = date_data['minutes']
            # Convert minutes to hours
            day_hours += day_minutes // 60
            day_minutes = day_minutes % 60
            day_total = f"{day_hours}:{day_minutes:02d}"

            self.work_hours_tree.insert('', tk.END, values=(
                f"סיכום {date_display}",
                '',
                '',
                '',
                day_hours,
                day_minutes,
                day_total,
                ''
            ), tags=('summary',))

        # Configure summary tag
        self.work_hours_tree.tag_configure('summary', background='#d5e8d4', font=('Segoe UI', 10, 'bold'))

        # Convert total minutes to hours
        total_hours += total_minutes // 60
        total_minutes = total_minutes % 60

        # Update count label
        count = len(records)
        self.work_hours_count_label.config(
            text=f"סה\"כ: {count} רשומות | {total_hours}:{total_minutes:02d} שעות"
        )

    def filter_work_hours(self):
        """Filter work hours by date range"""
        start_date = self.work_hours_start_date.get_date().strftime('%Y-%m-%d')
        end_date = self.work_hours_end_date.get_date().strftime('%Y-%m-%d')

        # Clear existing items
        for item in self.work_hours_tree.get_children():
            self.work_hours_tree.delete(item)

        # Get filtered records
        records = self.db.get_work_hours_by_date_range(start_date, end_date)

        total_hours = 0
        total_minutes = 0

        # Group records by date for summaries
        date_totals = {}
        for record in records:
            date_key = record['date']
            if date_key not in date_totals:
                date_totals[date_key] = {'hours': 0, 'minutes': 0, 'records': []}
            date_totals[date_key]['hours'] += record.get('hours', 0) or 0
            date_totals[date_key]['minutes'] += record.get('minutes', 0) or 0
            date_totals[date_key]['records'].append(record)

        # Sort dates ascending (earliest first, latest last)
        sorted_dates = sorted(date_totals.keys(), reverse=False)

        for date_key in sorted_dates:
            date_data = date_totals[date_key]

            # Format date for display
            date_display = date_key
            try:
                date_display = datetime.strptime(date_key, '%Y-%m-%d').strftime('%d/%m/%Y')
            except:
                pass

            # Insert records for this date
            for record in date_data['records']:
                hours = record.get('hours', 0) or 0
                minutes = record.get('minutes', 0) or 0

                # Calculate total time display
                total_time = f"{hours}:{minutes:02d}"

                # Get work type display
                work_type = record.get('work_type', '')
                if work_type == 'אחר' and record.get('work_type_detail'):
                    work_type = f"אחר - {record['work_type_detail']}"

                self.work_hours_tree.insert('', tk.END, values=(
                    date_display,
                    record['client_name'],
                    record.get('client_number', ''),
                    work_type,
                    hours,
                    minutes,
                    total_time,
                    record.get('notes', '') or ''
                ), tags=(str(record['id']),))

                total_hours += hours
                total_minutes += minutes

            # Insert summary row for this date
            day_hours = date_data['hours']
            day_minutes = date_data['minutes']
            # Convert minutes to hours
            day_hours += day_minutes // 60
            day_minutes = day_minutes % 60
            day_total = f"{day_hours}:{day_minutes:02d}"

            self.work_hours_tree.insert('', tk.END, values=(
                f"סיכום {date_display}",
                '',
                '',
                '',
                day_hours,
                day_minutes,
                day_total,
                ''
            ), tags=('summary',))

        # Configure summary tag
        self.work_hours_tree.tag_configure('summary', background='#d5e8d4', font=('Segoe UI', 10, 'bold'))

        # Convert total minutes to hours
        total_hours += total_minutes // 60
        total_minutes = total_minutes % 60

        # Update count label
        count = len(records)
        self.work_hours_count_label.config(
            text=f"מוצג: {count} רשומות | {total_hours}:{total_minutes:02d} שעות"
        )

    def show_work_hours_dialog(self, edit_mode=False, record_id=None):
        """Show dialog for adding/editing work hours"""
        dialog = tk.Toplevel(self.root)
        dialog.title("עריכת דיווח שעות" if edit_mode else "דיווח שעות עבודה")
        dialog.geometry("500x550")
        dialog.configure(bg='white')
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # Center the dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - dialog.winfo_width()) // 2
        y = (dialog.winfo_screenheight() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        title_text = "עריכת דיווח שעות" if edit_mode else "דיווח שעות עבודה"
        title_label = tk.Label(dialog, text=title_text, font=('Segoe UI', 14, 'bold'),
                               bg='white', fg='#2c3e50')
        title_label.pack(pady=15)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(fill=tk.BOTH, expand=True, padx=30)

        row = 0

        # Date field - defaults to today
        tk.Label(form_frame, text="תאריך:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))
        work_date = DateEntry(form_frame, width=27, background='#3498db',
                              foreground='white', borderwidth=2, font=('Segoe UI', 10),
                              date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        work_date.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Client name field with autocomplete
        tk.Label(form_frame, text="שם לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        client_name_var = tk.StringVar()
        client_name_entry = ttk.Entry(form_frame, textvariable=client_name_var, width=30, font=('Segoe UI', 10))
        client_name_entry.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Client number field
        tk.Label(form_frame, text="מספר לקוח:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        client_number_var = tk.StringVar()
        client_number_entry = ttk.Entry(form_frame, textvariable=client_number_var, width=30, font=('Segoe UI', 10))
        client_number_entry.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Autocomplete functionality
        autocomplete_listbox = None
        autocomplete_window = None
        selecting_from_list = False

        def update_autocomplete(*args):
            nonlocal autocomplete_listbox, autocomplete_window, selecting_from_list

            if selecting_from_list:
                return

            search_text = client_name_var.get().strip()

            # Close existing window
            if autocomplete_window:
                try:
                    autocomplete_window.destroy()
                except:
                    pass
                autocomplete_window = None

            if len(search_text) < 1:
                return

            # Search for matching clients
            all_clients = self.db.get_all_clients()
            matches = [c for c in all_clients if search_text in c['client_name']]

            if not matches:
                return

            # Create autocomplete dropdown
            autocomplete_window = tk.Toplevel(dialog)
            autocomplete_window.wm_overrideredirect(True)
            autocomplete_window.attributes('-topmost', True)
            autocomplete_window.lift()

            # Position below entry
            x = client_name_entry.winfo_rootx()
            y = client_name_entry.winfo_rooty() + client_name_entry.winfo_height()
            autocomplete_window.geometry(f"+{x}+{y}")

            autocomplete_listbox = tk.Listbox(autocomplete_window, width=40, height=min(6, len(matches)),
                                              font=('Segoe UI', 10), cursor='hand2')
            autocomplete_listbox.pack()

            for client in matches[:10]:
                autocomplete_listbox.insert(tk.END, f"{client['client_name']} ({client['client_number']})")

            def select_client(event=None):
                nonlocal autocomplete_window, selecting_from_list
                selecting_from_list = True
                try:
                    if autocomplete_listbox:
                        selection = autocomplete_listbox.curselection()
                        if selection:
                            selected = autocomplete_listbox.get(selection[0])
                            # Extract name and number
                            name = selected.rsplit(' (', 1)[0]
                            number = selected.rsplit(' (', 1)[1].rstrip(')')
                            client_name_var.set(name)
                            client_number_var.set(number)
                    if autocomplete_window:
                        autocomplete_window.destroy()
                        autocomplete_window = None
                except:
                    pass
                selecting_from_list = False

            def on_listbox_click(event):
                # Select the item under cursor
                autocomplete_listbox.selection_clear(0, tk.END)
                index = autocomplete_listbox.nearest(event.y)
                autocomplete_listbox.selection_set(index)
                autocomplete_listbox.activate(index)
                select_client()

            autocomplete_listbox.bind('<Button-1>', on_listbox_click)
            autocomplete_listbox.bind('<Return>', select_client)

        client_name_var.trace('w', update_autocomplete)

        # Auto-fill client number when name changes
        def on_name_focus_out(*args):
            nonlocal autocomplete_window
            # Delay to allow click on listbox
            def delayed_close():
                nonlocal autocomplete_window
                if autocomplete_window:
                    try:
                        autocomplete_window.destroy()
                    except:
                        pass
                    autocomplete_window = None

                name = client_name_var.get().strip()
                if name and not client_number_var.get().strip():
                    clients = self.db.get_all_clients()
                    for client in clients:
                        if client['client_name'] == name:
                            client_number_var.set(client['client_number'])
                            break

            dialog.after(300, delayed_close)

        client_name_entry.bind('<FocusOut>', on_name_focus_out)

        # Work type field
        tk.Label(form_frame, text="סוג עבודה:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        work_type_var = tk.StringVar(value='ביקורת')
        work_type_options = ['ביקורת', 'דוח רבעוני', 'מס', 'אחר']
        work_type_combo = ttk.Combobox(form_frame, textvariable=work_type_var,
                                       values=work_type_options, state='readonly', width=27, font=('Segoe UI', 10))
        work_type_combo.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Work type detail field (for "אחר")
        tk.Label(form_frame, text="פירוט (אם אחר):", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        work_type_detail_var = tk.StringVar()
        work_type_detail_entry = ttk.Entry(form_frame, textvariable=work_type_detail_var, width=30,
                                           font=('Segoe UI', 10), state='disabled')
        work_type_detail_entry.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Enable/disable detail field based on work type
        def on_work_type_change(*args):
            if work_type_var.get() == 'אחר':
                work_type_detail_entry.config(state='normal')
            else:
                work_type_detail_entry.config(state='disabled')
                work_type_detail_var.set('')

        work_type_var.trace('w', on_work_type_change)

        # Hours field
        tk.Label(form_frame, text="שעות:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        hours_frame = tk.Frame(form_frame, bg='white')
        hours_frame.grid(row=row, column=1, sticky='w', pady=10)

        hours_var = tk.StringVar(value='0')
        hours_spinbox = ttk.Spinbox(hours_frame, from_=0, to=24, textvariable=hours_var,
                                    width=5, font=('Segoe UI', 10))
        hours_spinbox.pack(side=tk.RIGHT)
        tk.Label(hours_frame, text="שעות", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(0, 5))
        row += 1

        # Minutes field
        tk.Label(form_frame, text="דקות:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=10, padx=(0, 10))

        minutes_frame = tk.Frame(form_frame, bg='white')
        minutes_frame.grid(row=row, column=1, sticky='w', pady=10)

        minutes_var = tk.StringVar(value='0')
        minutes_spinbox = ttk.Spinbox(minutes_frame, from_=0, to=59, textvariable=minutes_var,
                                      width=5, font=('Segoe UI', 10))
        minutes_spinbox.pack(side=tk.RIGHT)
        tk.Label(minutes_frame, text="דקות", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(0, 5))
        row += 1

        # Notes field
        tk.Label(form_frame, text="הערות:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='ne', pady=10, padx=(0, 10))

        notes_text = tk.Text(form_frame, height=3, width=30, font=('Segoe UI', 10))
        notes_text.grid(row=row, column=1, sticky='w', pady=10)
        row += 1

        # Load existing data if editing
        if edit_mode and record_id:
            record = self.db.get_work_hours_by_id(record_id)
            if record:
                try:
                    date_obj = datetime.strptime(record['date'], '%Y-%m-%d')
                    work_date.set_date(date_obj)
                except:
                    pass
                client_name_var.set(record['client_name'])
                client_number_var.set(record.get('client_number', ''))
                work_type_var.set(record['work_type'])
                if record.get('work_type_detail'):
                    work_type_detail_var.set(record['work_type_detail'])
                hours_var.set(str(record.get('hours', 0)))
                minutes_var.set(str(record.get('minutes', 0)))
                if record.get('notes'):
                    notes_text.insert('1.0', record['notes'])

        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_work_hours():
            c_name = client_name_var.get().strip()
            c_number = client_number_var.get().strip()
            w_type = work_type_var.get()
            w_detail = work_type_detail_var.get().strip() if w_type == 'אחר' else None

            if not c_name:
                messagebox.showwarning("אזהרה", "יש להזין שם לקוח")
                return

            try:
                hours = int(hours_var.get())
            except:
                hours = 0

            try:
                minutes = int(minutes_var.get())
            except:
                minutes = 0

            if hours == 0 and minutes == 0:
                messagebox.showwarning("אזהרה", "יש להזין מספר שעות או דקות")
                return

            date_str = work_date.get_date().strftime('%Y-%m-%d')
            notes = notes_text.get('1.0', tk.END).strip()

            if edit_mode and record_id:
                success = self.db.update_work_hours(
                    record_id, date_str, c_name, c_number, w_type, w_detail,
                    hours, minutes, notes
                )
                if success:
                    messagebox.showinfo("הצלחה", "הרשומה עודכנה בהצלחה!")
                else:
                    messagebox.showerror("שגיאה", "לא ניתן לעדכן את הרשומה")
            else:
                self.db.add_work_hours(date_str, c_name, c_number, w_type, w_detail,
                                       hours, minutes, notes)
                messagebox.showinfo("הצלחה", f"דיווח שעות עבור '{c_name}' נוסף בהצלחה!")

            self.load_work_hours()
            dialog.destroy()

        save_btn = tk.Button(btn_frame, text="שמור", command=save_work_hours,
                            font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                            padx=20, pady=5, cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=10)

        cancel_btn = tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                              font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                              padx=20, pady=5, cursor='hand2')
        cancel_btn.pack(side=tk.RIGHT, padx=10)

    def edit_selected_work_hours(self):
        """Edit the selected work hours record"""
        selection = self.work_hours_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה לעריכה")
            return

        item = self.work_hours_tree.item(selection[0])
        tags = item['tags']
        record_id = int(tags[0])

        self.show_work_hours_dialog(edit_mode=True, record_id=record_id)

    def delete_selected_work_hours(self):
        """Delete the selected work hours record"""
        selection = self.work_hours_tree.selection()
        if not selection:
            messagebox.showwarning("אזהרה", "יש לבחור רשומה למחיקה")
            return

        item = self.work_hours_tree.item(selection[0])
        tags = item['tags']
        values = item['values']
        client_name = values[1]
        date = values[0]

        record_id = int(tags[0])

        if messagebox.askyesno("אישור מחיקה", f"האם אתה בטוח שברצונך למחוק את הדיווח?\n\nלקוח: {client_name}\nתאריך: {date}"):
            success = self.db.delete_work_hours(record_id)
            if success:
                messagebox.showinfo("הצלחה", "הרשומה נמחקה בהצלחה!")
                self.load_work_hours()
            else:
                messagebox.showerror("שגיאה", "לא ניתן למחוק את הרשומה")

    def export_work_hours_to_excel(self):
        """Export work hours data to Excel file"""
        filename = filedialog.asksaveasfilename(
            title="שמור קובץ אקסל",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"שעות_עבודה_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )

        if not filename:
            return

        try:
            # Gather data from treeview
            data = []
            for item in self.work_hours_tree.get_children():
                values = self.work_hours_tree.item(item)['values']
                data.append({
                    'תאריך': values[0],
                    'שם לקוח': values[1],
                    'מספר לקוח': values[2],
                    'סוג עבודה': values[3],
                    'שעות': values[4],
                    'דקות': values[5],
                    'סה"כ זמן': values[6],
                    'הערות': values[7]
                })

            df = pd.DataFrame(data)

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='שעות עבודה')

                workbook = writer.book
                worksheet = writer.sheets['שעות עבודה']

                # Adjust column widths
                column_widths = {
                    'A': 12, 'B': 25, 'C': 12, 'D': 15, 'E': 8,
                    'F': 8, 'G': 12, 'H': 25
                }
                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width

                # Set RTL direction
                worksheet.sheet_view.rightToLeft = True

            messagebox.showinfo("הצלחה", f"הקובץ נשמר בהצלחה:\n{filename}")

        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בייצוא לאקסל:\n{str(e)}")

    def create_todo_tab(self):
        """Create TO DO tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="TO DO")

        # Top frame with title and buttons
        top_frame = tk.Frame(tab, bg='white')
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        # Title
        title_label = tk.Label(top_frame, text="TO DO",
                              font=('Segoe UI', 16, 'bold'),
                              bg='white', fg='#2c3e50')
        title_label.pack(side=tk.LEFT, padx=10)

        # New task button (green)
        new_btn = tk.Button(top_frame, text="משימה חדשה",
                           command=self.show_new_todo_dialog,
                           font=('Segoe UI', 10, 'bold'),
                           bg='#27ae60', fg='white',
                           padx=15, pady=5, cursor='hand2')
        new_btn.pack(side=tk.RIGHT, padx=5)

        # Update task button (blue)
        update_btn = tk.Button(top_frame, text="עדכון משימה",
                              command=self.edit_selected_todo,
                              font=('Segoe UI', 10, 'bold'),
                              bg='#3498db', fg='white',
                              padx=15, pady=5, cursor='hand2')
        update_btn.pack(side=tk.RIGHT, padx=5)

        # Delete task button (red)
        delete_btn = tk.Button(top_frame, text="מחיקת משימה",
                              command=self.delete_selected_todo,
                              font=('Segoe UI', 10, 'bold'),
                              bg='#e74c3c', fg='white',
                              padx=15, pady=5, cursor='hand2')
        delete_btn.pack(side=tk.RIGHT, padx=5)

        # Count label
        self.todo_count_label = tk.Label(top_frame, text="סה\"כ: 0 משימות",
                                         font=('Segoe UI', 10), bg='white')
        self.todo_count_label.pack(side=tk.RIGHT, padx=20)

        # Treeview for todo records
        tree_frame = tk.Frame(tab)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Scrollbars
        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        columns = ('created_datetime', 'task_description', 'due_datetime',
                   'employee_name', 'reminder_datetime', 'status')
        self.todo_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                      yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.config(command=self.todo_tree.yview)
        x_scroll.config(command=self.todo_tree.xview)

        # Column headings
        self.todo_tree.heading('created_datetime', text='תאריך יצירה')
        self.todo_tree.heading('task_description', text='משימה')
        self.todo_tree.heading('due_datetime', text='תאריך הגשה')
        self.todo_tree.heading('employee_name', text='עובד')
        self.todo_tree.heading('reminder_datetime', text='תזכורת')
        self.todo_tree.heading('status', text='סטטוס')

        # Column widths
        self.todo_tree.column('created_datetime', width=130, anchor='center')
        self.todo_tree.column('task_description', width=300, anchor='e')
        self.todo_tree.column('due_datetime', width=130, anchor='center')
        self.todo_tree.column('employee_name', width=80, anchor='center')
        self.todo_tree.column('reminder_datetime', width=130, anchor='center')
        self.todo_tree.column('status', width=80, anchor='center')

        # Configure tags for status colors
        self.todo_tree.tag_configure('open', background='#fff3cd')  # Yellow - open
        self.todo_tree.tag_configure('closed', background='#ccffcc')  # Green - closed
        self.todo_tree.tag_configure('overdue', background='#f8d7da')  # Red - overdue

        # Pack treeview and scrollbars
        y_scroll.pack(side=tk.LEFT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.todo_tree.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Bind double-click to edit
        self.todo_tree.bind('<Double-1>', lambda e: self.edit_selected_todo())

        # Load data
        self.load_todos()

    def load_todos(self):
        """Load todo records into treeview"""
        # Clear existing items
        for item in self.todo_tree.get_children():
            self.todo_tree.delete(item)

        # Get all todos
        todos = self.db.get_all_todos()

        open_count = 0
        closed_count = 0
        overdue_count = 0

        # Get current time for comparison
        now = datetime.now()

        for todo in todos:
            # Format datetimes for display
            created = todo.get('created_datetime', '')
            due = todo.get('due_datetime', '') or ''
            reminder = todo.get('reminder_datetime', '') or ''
            employee = todo.get('employee_name', '') or ''
            status = todo.get('status', 'פתוח')

            # Determine tag based on status and due date
            if status == 'סגור':
                tag = 'closed'
                closed_count += 1
            else:
                open_count += 1
                # Check if task is overdue
                if due:
                    try:
                        due_datetime = datetime.strptime(due, '%Y-%m-%d %H:%M')
                        if due_datetime < now:
                            tag = 'overdue'
                            overdue_count += 1
                        else:
                            tag = 'open'
                    except:
                        tag = 'open'
                else:
                    tag = 'open'

            self.todo_tree.insert('', tk.END, values=(
                created,
                todo.get('task_description', ''),
                due,
                employee,
                reminder,
                status
            ), tags=(str(todo['id']), tag))

        # Update count label
        self.todo_count_label.config(text=f"סה\"כ: {len(todos)} משימות | פתוחות: {open_count} | סגורות: {closed_count} | באיחור: {overdue_count}")

    def edit_selected_todo(self):
        """Edit selected todo record"""
        selected = self.todo_tree.selection()
        if not selected:
            messagebox.showwarning("אזהרה", "יש לבחור משימה לעריכה")
            return

        item = selected[0]
        tags = self.todo_tree.item(item, 'tags')
        todo_id = int(tags[0]) if tags else None

        if todo_id:
            self.show_new_todo_dialog(todo_id=todo_id)

    def delete_selected_todo(self):
        """Delete selected todo record"""
        selected = self.todo_tree.selection()
        if not selected:
            messagebox.showwarning("אזהרה", "יש לבחור משימה למחיקה")
            return

        if messagebox.askyesno("אישור מחיקה", "האם אתה בטוח שברצונך למחוק את המשימה?"):
            item = selected[0]
            tags = self.todo_tree.item(item, 'tags')
            todo_id = int(tags[0]) if tags else None

            if todo_id:
                success = self.db.delete_todo(todo_id)
                if success:
                    messagebox.showinfo("הצלחה", "המשימה נמחקה בהצלחה")
                    self.load_todos()
                else:
                    messagebox.showerror("שגיאה", "לא ניתן למחוק את המשימה")

    def show_new_todo_dialog(self, todo_id=None):
        """Show dialog for adding/editing a todo"""
        dialog = tk.Toplevel(self.root)
        dialog.title("משימה חדשה" if not todo_id else "עריכת משימה")
        dialog.geometry("500x550")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        # Center dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - 500) // 2
        y = (dialog.winfo_screenheight() - 550) // 2
        dialog.geometry(f"+{x}+{y}")

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(padx=20, pady=20, fill=tk.BOTH, expand=True)

        row = 0

        # תאריך ושעה (created)
        tk.Label(form_frame, text="תאריך ושעה:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))

        created_frame = tk.Frame(form_frame, bg='white')
        created_frame.grid(row=row, column=1, sticky='w', pady=8)

        created_date = DateEntry(created_frame, width=12, background='#3498db',
                                foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        created_date.pack(side=tk.RIGHT)

        tk.Label(created_frame, text="שעה:", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        created_minute = ttk.Combobox(created_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        created_minute.set(datetime.now().strftime("%M"))
        created_minute.pack(side=tk.RIGHT)

        tk.Label(created_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        created_hour = ttk.Combobox(created_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        created_hour.set(datetime.now().strftime("%H"))
        created_hour.pack(side=tk.RIGHT)
        row += 1

        # משימה - מלל חופשי
        tk.Label(form_frame, text="משימה:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='ne', pady=8, padx=(0, 10))
        task_text = tk.Text(form_frame, height=3, width=35, font=('Segoe UI', 10))
        task_text.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # תאריך הגשה
        tk.Label(form_frame, text="תאריך הגשה:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))

        due_frame = tk.Frame(form_frame, bg='white')
        due_frame.grid(row=row, column=1, sticky='w', pady=8)

        due_date = DateEntry(due_frame, width=12, background='#3498db',
                            foreground='white', borderwidth=2, font=('Segoe UI', 10),
                            date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        due_date.pack(side=tk.RIGHT)
        due_date.delete(0, tk.END)

        tk.Label(due_frame, text="שעה:", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        due_minute = ttk.Combobox(due_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        due_minute.set("00")
        due_minute.pack(side=tk.RIGHT)

        tk.Label(due_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        due_hour = ttk.Combobox(due_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        due_hour.set("09")
        due_hour.pack(side=tk.RIGHT)
        row += 1

        # להקצות לעובד
        tk.Label(form_frame, text="להקצות לעובד:", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=0, sticky='e', pady=8, padx=(0, 10))
        assign_var = tk.StringVar(value='לא')
        assign_combo = ttk.Combobox(form_frame, textvariable=assign_var, values=['לא', 'כן'],
                                    state='readonly', width=10, font=('Segoe UI', 10))
        assign_combo.grid(row=row, column=1, sticky='w', pady=8)
        row += 1

        # שם עובד (hidden initially)
        employee_label = tk.Label(form_frame, text="שם עובד:", font=('Segoe UI', 10), bg='white')
        employee_var = tk.StringVar()
        employees = ['נועה', 'יבגני', 'אלינור', 'שירן', 'חנן']
        employee_combo = ttk.Combobox(form_frame, textvariable=employee_var, values=employees,
                                      state='readonly', width=15, font=('Segoe UI', 10))
        employee_row = row
        row += 1

        # צריך תזכורת (hidden initially)
        reminder_label = tk.Label(form_frame, text="צריך תזכורת?", font=('Segoe UI', 10), bg='white')
        reminder_var = tk.StringVar(value='לא')
        reminder_combo = ttk.Combobox(form_frame, textvariable=reminder_var, values=['לא', 'כן'],
                                      state='readonly', width=10, font=('Segoe UI', 10))
        reminder_row = row
        row += 1

        # תאריך תזכורת (hidden initially)
        reminder_date_label = tk.Label(form_frame, text="תאריך תזכורת:", font=('Segoe UI', 10), bg='white')
        reminder_date_frame = tk.Frame(form_frame, bg='white')

        reminder_date = DateEntry(reminder_date_frame, width=12, background='#3498db',
                                 foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                 date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        reminder_date.pack(side=tk.RIGHT)
        reminder_date.delete(0, tk.END)

        tk.Label(reminder_date_frame, text="שעה:", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        reminder_minute = ttk.Combobox(reminder_date_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        reminder_minute.set("00")
        reminder_minute.pack(side=tk.RIGHT)

        tk.Label(reminder_date_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        reminder_hour = ttk.Combobox(reminder_date_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        reminder_hour.set("09")
        reminder_hour.pack(side=tk.RIGHT)
        reminder_date_row = row
        row += 1

        # לסגור את הטופס (hidden initially)
        close_label = tk.Label(form_frame, text="לסגור את הטופס?", font=('Segoe UI', 10), bg='white')
        close_var = tk.StringVar(value='לא')
        close_combo = ttk.Combobox(form_frame, textvariable=close_var, values=['לא', 'כן'],
                                   state='readonly', width=10, font=('Segoe UI', 10))
        close_row = row
        row += 1

        def update_visibility(*args):
            """Update visibility of dynamic fields"""
            # Hide all dynamic fields first
            employee_label.grid_forget()
            employee_combo.grid_forget()
            reminder_label.grid_forget()
            reminder_combo.grid_forget()
            reminder_date_label.grid_forget()
            reminder_date_frame.grid_forget()
            close_label.grid_forget()
            close_combo.grid_forget()

            if assign_var.get() == 'כן':
                # Show employee selection
                employee_label.grid(row=employee_row, column=0, sticky='e', pady=8, padx=(0, 10))
                employee_combo.grid(row=employee_row, column=1, sticky='w', pady=8)
            else:
                # Show reminder question
                reminder_label.grid(row=reminder_row, column=0, sticky='e', pady=8, padx=(0, 10))
                reminder_combo.grid(row=reminder_row, column=1, sticky='w', pady=8)

                if reminder_var.get() == 'כן':
                    # Show reminder date
                    reminder_date_label.grid(row=reminder_date_row, column=0, sticky='e', pady=8, padx=(0, 10))
                    reminder_date_frame.grid(row=reminder_date_row, column=1, sticky='w', pady=8)
                elif reminder_var.get() == 'לא':
                    # Show close question
                    close_label.grid(row=close_row, column=0, sticky='e', pady=8, padx=(0, 10))
                    close_combo.grid(row=close_row, column=1, sticky='w', pady=8)

        assign_var.trace('w', update_visibility)
        reminder_var.trace('w', update_visibility)

        # Initial visibility
        update_visibility()

        # Load existing data if editing
        if todo_id:
            record = self.db.get_todo_by_id(todo_id)
            if record:
                # Parse created datetime
                if record.get('created_datetime'):
                    try:
                        dt = datetime.strptime(record['created_datetime'], '%Y-%m-%d %H:%M')
                        created_date.set_date(dt.date())
                        created_hour.set(f"{dt.hour:02d}")
                        created_minute.set(f"{dt.minute:02d}")
                    except:
                        pass

                task_text.insert('1.0', record.get('task_description', ''))

                # Parse due datetime
                if record.get('due_datetime'):
                    try:
                        dt = datetime.strptime(record['due_datetime'], '%Y-%m-%d %H:%M')
                        due_date.set_date(dt.date())
                        due_hour.set(f"{dt.hour:02d}")
                        due_minute.set(f"{dt.minute:02d}")
                    except:
                        pass

                assign_var.set(record.get('assign_to_employee', 'לא'))
                if record.get('employee_name'):
                    employee_var.set(record['employee_name'])

                reminder_var.set(record.get('needs_reminder', 'לא'))

                # Parse reminder datetime
                if record.get('reminder_datetime'):
                    try:
                        dt = datetime.strptime(record['reminder_datetime'], '%Y-%m-%d %H:%M')
                        reminder_date.set_date(dt.date())
                        reminder_hour.set(f"{dt.hour:02d}")
                        reminder_minute.set(f"{dt.minute:02d}")
                    except:
                        pass

                update_visibility()

        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_todo():
            task = task_text.get('1.0', tk.END).strip()
            if not task:
                messagebox.showwarning("אזהרה", "יש להזין תיאור משימה")
                return

            # Build created datetime
            try:
                created_dt = f"{created_date.get_date().strftime('%Y-%m-%d')} {created_hour.get()}:{created_minute.get()}"
            except:
                created_dt = datetime.now().strftime('%Y-%m-%d %H:%M')

            # Build due datetime
            due_dt = None
            try:
                if due_date.get():
                    due_dt = f"{due_date.get_date().strftime('%Y-%m-%d')} {due_hour.get()}:{due_minute.get()}"
            except:
                pass

            # Build reminder datetime
            reminder_dt = None
            try:
                if reminder_var.get() == 'כן' and reminder_date.get():
                    reminder_dt = f"{reminder_date.get_date().strftime('%Y-%m-%d')} {reminder_hour.get()}:{reminder_minute.get()}"
            except:
                pass

            # Get employee
            emp_name = employee_var.get() if assign_var.get() == 'כן' else None

            # Determine status
            status = 'סגור' if close_var.get() == 'כן' else 'פתוח'

            if todo_id:
                # Update existing
                success = self.db.update_todo(
                    todo_id, created_dt, task, due_dt,
                    assign_var.get(), emp_name,
                    reminder_var.get(), reminder_dt, status
                )
                if success:
                    messagebox.showinfo("הצלחה", "המשימה עודכנה בהצלחה!")
                else:
                    messagebox.showerror("שגיאה", "לא ניתן לעדכן את המשימה")
            else:
                # Add new
                self.db.add_todo(
                    created_dt, task, due_dt,
                    assign_var.get(), emp_name,
                    reminder_var.get(), reminder_dt, status
                )
                messagebox.showinfo("הצלחה", "המשימה נוספה בהצלחה!")

            self.load_todos()
            dialog.destroy()

        def handle_close_change(*args):
            if close_var.get() == 'כן':
                save_todo()

        close_var.trace('w', handle_close_change)

        save_btn = tk.Button(btn_frame, text="שמור", command=save_todo,
                            font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                            padx=20, pady=5, cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=10)

        cancel_btn = tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                              font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                              padx=20, pady=5, cursor='hand2')
        cancel_btn.pack(side=tk.RIGHT, padx=10)

    def check_reminders_loop(self):
        """Background thread that checks for reminders and overdue tasks"""
        while self.reminder_thread_running:
            try:
                # Check for pending reminders
                reminders = self.db.get_pending_reminders()
                if reminders:
                    self.root.after(0, self.show_reminder_notifications, reminders)

                # Check for overdue tasks
                overdue = self.db.get_overdue_tasks()
                if overdue:
                    self.root.after(0, self.show_overdue_notifications, overdue)

            except Exception as e:
                print(f"Error checking reminders: {e}")

            # Check every 60 seconds
            time.sleep(60)

    def show_reminder_notifications(self, reminders):
        """Show notification window for reminders"""
        if not reminders:
            return

        # Mark all reminders as shown immediately to prevent repeat notifications
        for reminder in reminders:
            self.db.mark_reminder_shown(reminder['id'])

        # Create notification window
        notification = tk.Toplevel(self.root)
        notification.title("תזכורת משימות")
        notification.geometry("600x500")
        notification.configure(bg='#fff3cd')
        notification.transient(self.root)
        notification.grab_set()
        notification.lift()
        notification.attributes('-topmost', True)

        # Center window
        notification.update_idletasks()
        x = (notification.winfo_screenwidth() - 600) // 2
        y = (notification.winfo_screenheight() - 500) // 2
        notification.geometry(f"+{x}+{y}")

        # Header
        header = tk.Frame(notification, bg='#ffc107', height=60)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        tk.Label(header, text="🔔 תזכורת משימות",
                font=('Segoe UI', 16, 'bold'),
                bg='#ffc107', fg='#000', anchor='e').pack(pady=15, fill=tk.X, padx=20)

        # Content frame
        content = tk.Frame(notification, bg='#fff3cd')
        content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(20, 10))

        # Info message
        tk.Label(content, text=f"יש {len(reminders)} משימות שהגיע זמן התזכורת שלהן:",
                font=('Segoe UI', 11, 'bold'),
                bg='#fff3cd', fg='#000', anchor='e', justify='right').pack(pady=(0, 10), fill=tk.X)

        # List tasks
        tasks_frame = tk.Frame(content, bg='white', relief=tk.SUNKEN, borderwidth=2)
        tasks_frame.pack(fill=tk.BOTH, expand=True)

        tasks_text = tk.Text(tasks_frame, wrap=tk.WORD, font=('Segoe UI', 10),
                            bg='white', fg='#000', padx=10, pady=10, height=8)
        tasks_text.tag_configure('rtl', justify='right')
        tasks_text.pack(fill=tk.BOTH, expand=True)

        for reminder in reminders:
            task_desc = reminder.get('task_description', '')
            reminder_time = reminder.get('reminder_datetime', '')
            tasks_text.insert(tk.END, f"{reminder_time} ⏰\n", ('time', 'rtl'))
            tasks_text.insert(tk.END, f"{task_desc}\n\n", ('task', 'rtl'))

        tasks_text.tag_config('time', foreground='#d35400', font=('Segoe UI', 10, 'bold'), justify='right')
        tasks_text.tag_config('task', foreground='#2c3e50', justify='right')
        tasks_text.tag_config('rtl', justify='right')
        tasks_text.config(state=tk.DISABLED)

        # Button frame - pack at bottom
        btn_frame = tk.Frame(notification, bg='#fff3cd')
        btn_frame.pack(side=tk.BOTTOM, pady=20)

        def close_and_mark():
            # Already marked as shown at start, just refresh and close
            self.load_todos()
            notification.destroy()

        def snooze_reminders():
            """Open dialog to set new reminder time for all tasks"""
            notification.destroy()

            # If multiple reminders, open snooze dialog for first one
            # (all already marked as shown at start)
            if len(reminders) >= 1:
                self.show_snooze_dialog(reminders[0])
            self.load_todos()

        tk.Button(btn_frame, text="דחה תזכורת",
                 command=snooze_reminders,
                 font=('Segoe UI', 11, 'bold'),
                 bg='#f39c12', fg='white',
                 padx=20, pady=10, cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="הבנתי",
                 command=close_and_mark,
                 font=('Segoe UI', 11, 'bold'),
                 bg='#27ae60', fg='white',
                 padx=30, pady=10, cursor='hand2').pack(side=tk.LEFT, padx=5)

    def show_overdue_notifications(self, overdue_tasks):
        """Show notification window for overdue tasks"""
        if not overdue_tasks:
            return

        # Mark all overdue tasks as shown immediately to prevent repeat notifications
        for task in overdue_tasks:
            self.db.mark_overdue_shown(task['id'])

        # Create notification window
        notification = tk.Toplevel(self.root)
        notification.title("משימות שעבר המועד שלהן")
        notification.geometry("600x500")
        notification.configure(bg='#f8d7da')
        notification.transient(self.root)
        notification.grab_set()
        notification.lift()
        notification.attributes('-topmost', True)

        # Center window
        notification.update_idletasks()
        x = (notification.winfo_screenwidth() - 600) // 2
        y = (notification.winfo_screenheight() - 500) // 2
        notification.geometry(f"+{x}+{y}")

        # Header
        header = tk.Frame(notification, bg='#dc3545', height=60)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        tk.Label(header, text="⚠️ משימות שעבר המועד",
                font=('Segoe UI', 16, 'bold'),
                bg='#dc3545', fg='white', anchor='e').pack(pady=15, fill=tk.X, padx=20)

        # Content frame
        content = tk.Frame(notification, bg='#f8d7da')
        content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(20, 10))

        # Info message
        tk.Label(content, text=f"יש {len(overdue_tasks)} משימות שעבר מועד ההגשה שלהן:",
                font=('Segoe UI', 11, 'bold'),
                bg='#f8d7da', fg='#721c24', anchor='e', justify='right').pack(pady=(0, 10), fill=tk.X)

        # List tasks
        tasks_frame = tk.Frame(content, bg='white', relief=tk.SUNKEN, borderwidth=2)
        tasks_frame.pack(fill=tk.BOTH, expand=True)

        tasks_text = tk.Text(tasks_frame, wrap=tk.WORD, font=('Segoe UI', 10),
                            bg='white', fg='#000', padx=10, pady=10, height=8)
        tasks_text.pack(fill=tk.BOTH, expand=True)

        for task in overdue_tasks:
            task_desc = task.get('task_description', '')
            due_time = task.get('due_datetime', '')
            tasks_text.insert(tk.END, f"{due_time} :מועד הגשה 📅\n", ('time', 'rtl'))
            tasks_text.insert(tk.END, f"{task_desc}\n\n", ('task', 'rtl'))

        tasks_text.tag_config('time', foreground='#c0392b', font=('Segoe UI', 10, 'bold'), justify='right')
        tasks_text.tag_config('task', foreground='#2c3e50', justify='right')
        tasks_text.tag_config('rtl', justify='right')
        tasks_text.config(state=tk.DISABLED)

        # Button frame - pack BEFORE content expands
        btn_frame = tk.Frame(notification, bg='#f8d7da')
        btn_frame.pack(side=tk.BOTTOM, pady=20)

        def close_and_mark():
            # Already marked as shown at start, just refresh and close
            self.load_todos()
            notification.destroy()

        def reschedule_tasks():
            """Open dialog to set new due date and reminder for tasks"""
            notification.destroy()

            # Open reschedule dialog for first task
            # (all already marked as shown at start)
            if len(overdue_tasks) >= 1:
                self.show_reschedule_dialog(overdue_tasks[0])
            self.load_todos()

        tk.Button(btn_frame, text="קבע מועד חדש",
                 command=reschedule_tasks,
                 font=('Segoe UI', 11, 'bold'),
                 bg='#f39c12', fg='white',
                 padx=20, pady=10, cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="הבנתי",
                 command=close_and_mark,
                 font=('Segoe UI', 11, 'bold'),
                 bg='#e74c3c', fg='white',
                 padx=30, pady=10, cursor='hand2').pack(side=tk.LEFT, padx=5)

    def show_snooze_dialog(self, task):
        """Show dialog to reschedule reminder time"""
        dialog = tk.Toplevel(self.root)
        dialog.title("דחיית תזכורת")
        dialog.geometry("400x250")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        # Center dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - 400) // 2
        y = (dialog.winfo_screenheight() - 250) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        tk.Label(dialog, text="דחיית תזכורת",
                font=('Segoe UI', 14, 'bold'),
                bg='white', fg='#2c3e50', anchor='e').pack(pady=15, fill=tk.X, padx=20)

        # Task description
        tk.Label(dialog, text=f"...{task.get('task_description', '')[:50]} :משימה",
                font=('Segoe UI', 10),
                bg='white', fg='#555', wraplength=350, anchor='e', justify='right').pack(pady=5, fill=tk.X, padx=20)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(padx=20, pady=10)

        # New reminder date
        reminder_frame = tk.Frame(form_frame, bg='white')
        reminder_frame.grid(row=0, column=0, sticky='e', pady=8)

        tk.Label(form_frame, text=":תזכורת חדשה", font=('Segoe UI', 10), bg='white').grid(
            row=0, column=1, sticky='e', pady=8, padx=(10, 0))

        reminder_date = DateEntry(reminder_frame, width=12, background='#3498db',
                                 foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                 date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        reminder_date.pack(side=tk.RIGHT)
        # Set to tomorrow by default
        reminder_date.set_date((datetime.now() + timedelta(days=1)).date())

        tk.Label(reminder_frame, text=":שעה", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        reminder_minute = ttk.Combobox(reminder_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        reminder_minute.set("00")
        reminder_minute.pack(side=tk.RIGHT)

        tk.Label(reminder_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        reminder_hour = ttk.Combobox(reminder_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        reminder_hour.set("09")
        reminder_hour.pack(side=tk.RIGHT)

        # Buttons
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_snooze():
            try:
                new_reminder = f"{reminder_date.get_date().strftime('%Y-%m-%d')} {reminder_hour.get()}:{reminder_minute.get()}"

                # Update the task with new reminder time and reset reminder_shown
                record = self.db.get_todo_by_id(task['id'])
                if record:
                    self.db.update_todo(
                        task['id'],
                        record['created_datetime'],
                        record['task_description'],
                        record.get('due_datetime'),
                        record.get('assign_to_employee', 'לא'),
                        record.get('employee_name'),
                        'כן',  # needs_reminder
                        new_reminder,
                        record.get('status', 'פתוח')
                    )
                    # Reset reminder_shown flag
                    conn = self.db.get_connection()
                    cursor = conn.cursor()
                    cursor.execute('UPDATE todos SET reminder_shown = "לא" WHERE id = ?', (task['id'],))
                    conn.commit()
                    conn.close()

                    self.load_todos()
                    messagebox.showinfo("הצלחה", f"התזכורת נדחתה ל-{new_reminder}")
                    dialog.destroy()
            except Exception as e:
                messagebox.showerror("שגיאה", f"שגיאה בעדכון התזכורת:\n{str(e)}")

        tk.Button(btn_frame, text="שמור", command=save_snooze,
                 font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                 padx=20, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                 font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                 padx=20, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=5)

    def show_reschedule_dialog(self, task):
        """Show dialog to reschedule due date and optionally set reminder"""
        dialog = tk.Toplevel(self.root)
        dialog.title("קביעת מועד חדש")
        dialog.geometry("450x400")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        # Center dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - 450) // 2
        y = (dialog.winfo_screenheight() - 400) // 2
        dialog.geometry(f"+{x}+{y}")

        # Title
        tk.Label(dialog, text="קביעת מועד הגשה חדש",
                font=('Segoe UI', 14, 'bold'),
                bg='white', fg='#2c3e50', anchor='e').pack(pady=15, fill=tk.X, padx=20)

        # Task description
        tk.Label(dialog, text=f"...{task.get('task_description', '')[:50]} :משימה",
                font=('Segoe UI', 10),
                bg='white', fg='#555', wraplength=400, anchor='e', justify='right').pack(pady=5, fill=tk.X, padx=20)

        # Form frame
        form_frame = tk.Frame(dialog, bg='white')
        form_frame.pack(padx=20, pady=10)

        row = 0

        # New due date
        due_frame = tk.Frame(form_frame, bg='white')
        due_frame.grid(row=row, column=0, sticky='e', pady=8)

        tk.Label(form_frame, text=":מועד הגשה חדש", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=1, sticky='e', pady=8, padx=(10, 0))

        due_date = DateEntry(due_frame, width=12, background='#3498db',
                            foreground='white', borderwidth=2, font=('Segoe UI', 10),
                            date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        due_date.pack(side=tk.RIGHT)
        # Set to next week by default
        due_date.set_date((datetime.now() + timedelta(days=7)).date())

        tk.Label(due_frame, text=":שעה", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        due_minute = ttk.Combobox(due_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        due_minute.set("00")
        due_minute.pack(side=tk.RIGHT)

        tk.Label(due_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        due_hour = ttk.Combobox(due_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        due_hour.set("17")
        due_hour.pack(side=tk.RIGHT)
        row += 1

        # Reminder option
        reminder_var = tk.StringVar(value='כן')
        reminder_combo = ttk.Combobox(form_frame, textvariable=reminder_var, values=['לא', 'כן'],
                                      state='readonly', width=10, font=('Segoe UI', 10))
        reminder_combo.grid(row=row, column=0, sticky='e', pady=8)
        tk.Label(form_frame, text="?להוסיף תזכורת", font=('Segoe UI', 10), bg='white').grid(
            row=row, column=1, sticky='e', pady=8, padx=(10, 0))
        row += 1

        # Reminder date (initially visible)
        reminder_label = tk.Label(form_frame, text=":תאריך תזכורת", font=('Segoe UI', 10), bg='white')
        reminder_date_frame = tk.Frame(form_frame, bg='white')

        reminder_date = DateEntry(reminder_date_frame, width=12, background='#3498db',
                                 foreground='white', borderwidth=2, font=('Segoe UI', 10),
                                 date_pattern='dd/mm/yyyy', locale='he_IL', firstweekday='sunday')
        reminder_date.pack(side=tk.RIGHT)
        # Set to 2 days before due date
        reminder_date.set_date((datetime.now() + timedelta(days=5)).date())

        tk.Label(reminder_date_frame, text=":שעה", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT, padx=(10, 5))
        reminder_minute = ttk.Combobox(reminder_date_frame, width=3, values=[f"{i:02d}" for i in range(0, 60, 5)], state='readonly')
        reminder_minute.set("00")
        reminder_minute.pack(side=tk.RIGHT)

        tk.Label(reminder_date_frame, text=":", font=('Segoe UI', 9), bg='white').pack(side=tk.RIGHT)
        reminder_hour = ttk.Combobox(reminder_date_frame, width=3, values=[f"{i:02d}" for i in range(24)], state='readonly')
        reminder_hour.set("09")
        reminder_hour.pack(side=tk.RIGHT)

        reminder_row = row

        def update_reminder_visibility(*args):
            if reminder_var.get() == 'כן':
                reminder_date_frame.grid(row=reminder_row, column=0, sticky='e', pady=8)
                reminder_label.grid(row=reminder_row, column=1, sticky='e', pady=8, padx=(10, 0))
            else:
                reminder_label.grid_forget()
                reminder_date_frame.grid_forget()

        reminder_var.trace('w', update_reminder_visibility)
        update_reminder_visibility()

        # Buttons
        btn_frame = tk.Frame(dialog, bg='white')
        btn_frame.pack(pady=20)

        def save_reschedule():
            try:
                new_due = f"{due_date.get_date().strftime('%Y-%m-%d')} {due_hour.get()}:{due_minute.get()}"

                new_reminder = None
                if reminder_var.get() == 'כן':
                    new_reminder = f"{reminder_date.get_date().strftime('%Y-%m-%d')} {reminder_hour.get()}:{reminder_minute.get()}"

                # Update the task
                record = self.db.get_todo_by_id(task['id'])
                if record:
                    self.db.update_todo(
                        task['id'],
                        record['created_datetime'],
                        record['task_description'],
                        new_due,
                        record.get('assign_to_employee', 'לא'),
                        record.get('employee_name'),
                        reminder_var.get(),
                        new_reminder,
                        record.get('status', 'פתוח')
                    )
                    # Reset both flags
                    conn = self.db.get_connection()
                    cursor = conn.cursor()
                    cursor.execute('UPDATE todos SET overdue_shown = "לא", reminder_shown = "לא" WHERE id = ?', (task['id'],))
                    conn.commit()
                    conn.close()

                    self.load_todos()
                    messagebox.showinfo("הצלחה", f"המשימה עודכנה\nמועד הגשה חדש: {new_due}")
                    dialog.destroy()
            except Exception as e:
                messagebox.showerror("שגיאה", f"שגיאה בעדכון המשימה:\n{str(e)}")

        tk.Button(btn_frame, text="שמור", command=save_reschedule,
                 font=('Segoe UI', 10, 'bold'), bg='#27ae60', fg='white',
                 padx=20, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="ביטול", command=dialog.destroy,
                 font=('Segoe UI', 10, 'bold'), bg='#95a5a6', fg='white',
                 padx=20, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=5)

    # ============ Dashboard Methods ============

    def create_dashboard_tab(self):
        """Create the main dashboard tab with sub-tabs - Modern Streamlit-like design"""
        dashboard_frame = ttk.Frame(self.notebook)
        self.notebook.add(dashboard_frame, text="דשבורד")

        # Gradient-like header
        header_frame = tk.Frame(dashboard_frame, bg='#2c3e50', height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        # Header content frame with gradient effect
        header_inner = tk.Frame(header_frame, bg='#2c3e50')
        header_inner.pack(fill=tk.BOTH, expand=True)

        # Title with icon
        tk.Label(header_inner, text="📊  דשבורד ניהולי",
                font=('Segoe UI', 18, 'bold'), bg='#2c3e50', fg='white',
                padx=25, pady=15).pack(side=tk.LEFT)

        # Refresh button - modern style
        refresh_btn = tk.Button(header_inner, text="🔄 רענן",
                 font=('Segoe UI', 10, 'bold'), bg='#3498db', fg='white',
                 padx=20, pady=8, cursor='hand2', relief=tk.FLAT,
                 activebackground='#2980b9', activeforeground='white',
                 command=self.refresh_dashboard)
        refresh_btn.pack(side=tk.RIGHT, padx=25, pady=12)

        # Date/Time info
        current_time = datetime.now().strftime('%d/%m/%Y  |  %H:%M')
        tk.Label(header_inner, text=f"📅 {current_time}",
                font=('Segoe UI', 10), bg='#2c3e50', fg='#bdc3c7',
                padx=10).pack(side=tk.RIGHT)

        # Create sub-notebook for dashboard sections with custom style
        style = ttk.Style()
        style.configure('Dashboard.TNotebook.Tab', font=('Segoe UI', 11, 'bold'), padding=[20, 10])

        self.dashboard_notebook = ttk.Notebook(dashboard_frame, style='Dashboard.TNotebook')
        self.dashboard_notebook.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

        # Create three sub-tabs
        self.billing_dashboard_frame = ttk.Frame(self.dashboard_notebook)
        self.audit_tax_dashboard_frame = ttk.Frame(self.dashboard_notebook)
        self.hours_dashboard_frame = ttk.Frame(self.dashboard_notebook)

        self.dashboard_notebook.add(self.billing_dashboard_frame, text="💰 חיובים")
        self.dashboard_notebook.add(self.audit_tax_dashboard_frame, text="📋 ביקורת ומס")
        self.dashboard_notebook.add(self.hours_dashboard_frame, text="⏱️ שעות עבודה")

        # Populate each sub-tab
        self.create_billing_dashboard()
        self.create_audit_tax_dashboard()
        self.create_hours_dashboard()

    def create_metric_card(self, parent, title, value, subtitle=None, color='#3498db', icon=''):
        """Create a modern metric card like Streamlit"""
        card = tk.Frame(parent, bg='white', relief=tk.FLAT, bd=0,
                       highlightbackground=color, highlightthickness=3)
        card.pack(side=tk.LEFT, padx=10, pady=10, fill=tk.BOTH, expand=True)

        # Inner padding frame
        inner = tk.Frame(card, bg='white', padx=20, pady=15)
        inner.pack(fill=tk.BOTH, expand=True)

        # Title with icon
        title_text = f"{icon}  {title}" if icon else title
        tk.Label(inner, text=title_text, font=('Segoe UI', 10),
                bg='white', fg='#7f8c8d').pack(anchor='w')

        # Value - large and bold
        tk.Label(inner, text=value, font=('Segoe UI', 24, 'bold'),
                bg='white', fg='#2c3e50').pack(anchor='w', pady=(5, 0))

        # Subtitle/delta if provided
        if subtitle:
            tk.Label(inner, text=subtitle, font=('Segoe UI', 10),
                    bg='white', fg=color).pack(anchor='w')

    def create_billing_dashboard(self):
        """Create billing dashboard with modern Streamlit-like design"""
        # Create scrollable canvas
        canvas = tk.Canvas(self.billing_dashboard_frame, bg=self.dashboard_colors['background'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.billing_dashboard_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=self.dashboard_colors['background'])

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", on_mousewheel)

        self.billing_scrollable_frame = scrollable_frame

        # Get data
        billing_summary = self.db.get_billing_summary()
        month_summary = self.db.get_current_month_billing_summary()
        clients_data = self.db.get_billing_by_client(friends_only=False)[:10]
        friends_data = self.db.get_billing_by_client(friends_only=True)[:10]
        month_clients = self.db.get_current_month_billing_by_client(friends_only=False)[:10]
        month_friends = self.db.get_current_month_billing_by_client(friends_only=True)[:10]

        # Section: Cumulative Summary
        section_header = tk.Frame(scrollable_frame, bg='#34495e')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="📈 סיכום מצטבר", font=('Segoe UI', 12, 'bold'),
                bg='#34495e', fg='white', padx=15, pady=8).pack(anchor='w')

        # Metric cards row
        metrics_frame = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        metrics_frame.pack(fill=tk.X, padx=15, pady=5)

        total = billing_summary['total']
        clients_pct = f"{(billing_summary['clients_total']/total*100):.1f}%" if total > 0 else "0%"
        friends_pct = f"{(billing_summary['friends_total']/total*100):.1f}%" if total > 0 else "0%"

        self.create_metric_card(metrics_frame, "סה״כ חיובים", f"₪{total:,.0f}", None, '#3498db', '💰')
        self.create_metric_card(metrics_frame, "חיובי לקוחות", f"₪{billing_summary['clients_total']:,.0f}", clients_pct, '#27ae60', '👤')
        self.create_metric_card(metrics_frame, "חיובי חברים", f"₪{billing_summary['friends_total']:,.0f}", friends_pct, '#9b59b6', '👥')

        # Charts row
        charts_frame = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        charts_frame.pack(fill=tk.X, padx=15, pady=10)

        self.create_donut_chart(charts_frame, billing_summary['clients_total'], billing_summary['friends_total'],
                               "חלוקת חיובים מצטברים", ['#3498db', '#9b59b6'], ['לקוחות', 'חברים'])
        self.create_billing_bar(charts_frame, clients_data, "Top 10 לקוחות - מצטבר", '#3498db')

        # Section: Current Month
        section_header2 = tk.Frame(scrollable_frame, bg='#27ae60')
        section_header2.pack(fill=tk.X, padx=15, pady=(20, 10))
        month_label = month_summary.get('month', datetime.now().strftime('%Y-%m'))
        tk.Label(section_header2, text=f"📅 חודש נוכחי ({month_label})", font=('Segoe UI', 12, 'bold'),
                bg='#27ae60', fg='white', padx=15, pady=8).pack(anchor='w')

        # Month metrics
        month_metrics = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        month_metrics.pack(fill=tk.X, padx=15, pady=5)

        month_total = month_summary['total']
        self.create_metric_card(month_metrics, "סה״כ חודש נוכחי", f"₪{month_total:,.0f}", None, '#27ae60', '📊')
        self.create_metric_card(month_metrics, "לקוחות - חודש", f"₪{month_summary['clients_total']:,.0f}", None, '#2ecc71', '👤')
        self.create_metric_card(month_metrics, "חברים - חודש", f"₪{month_summary['friends_total']:,.0f}", None, '#f39c12', '👥')

        # Month charts
        month_charts = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        month_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_donut_chart(month_charts, month_summary['clients_total'], month_summary['friends_total'],
                               "חלוקת חיובים - חודש נוכחי", ['#27ae60', '#f39c12'], ['לקוחות', 'חברים'])
        self.create_billing_bar(month_charts, month_clients, "Top 10 לקוחות - חודש נוכחי", '#27ae60')

    def create_donut_chart(self, parent, val1, val2, title, colors, labels):
        """Create a modern donut chart"""
        card = tk.Frame(parent, bg='white', relief=tk.FLAT, bd=0,
                       highlightbackground='#ecf0f1', highlightthickness=1)
        card.pack(side=tk.LEFT, padx=10, pady=5, fill=tk.BOTH, expand=True)

        # Title
        tk.Label(card, text=title, font=('Segoe UI', 11, 'bold'),
                bg='white', fg='#2c3e50', pady=10).pack()

        # Create donut chart
        fig = Figure(figsize=(3.5, 3), dpi=90)
        fig.patch.set_facecolor('white')
        ax = fig.add_subplot(111)

        total = val1 + val2
        if total > 0:
            sizes = [val1, val2]
            wedges, texts, autotexts = ax.pie(sizes, colors=colors,
                                              autopct='%1.1f%%', startangle=90,
                                              pctdistance=0.75,
                                              wedgeprops=dict(width=0.5, edgecolor='white'))

            # Center text
            ax.text(0, 0, f'₪{total:,.0f}', ha='center', va='center',
                   fontsize=11, fontweight='bold', color='#2c3e50')

            # Legend below
            ax.legend(wedges, [fix_hebrew(f'{labels[0]}: ₪{val1:,.0f}'),
                              fix_hebrew(f'{labels[1]}: ₪{val2:,.0f}')],
                     loc='upper center', bbox_to_anchor=(0.5, -0.05),
                     fontsize=8, frameon=False, ncol=2)

            for autotext in autotexts:
                autotext.set_fontsize(9)
                autotext.set_fontweight('bold')
                autotext.set_color('white')
        else:
            ax.text(0.5, 0.5, fix_hebrew('אין נתונים'), ha='center', va='center',
                   fontsize=12, transform=ax.transAxes, color='#7f8c8d')

        ax.axis('equal')
        fig.tight_layout()

        canvas_widget = FigureCanvasTkAgg(fig, card)
        canvas_widget.draw()
        canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.dashboard_canvases.append(canvas_widget)

    def create_billing_bar(self, parent, data, title, color):
        """Create a modern horizontal bar chart"""
        card = tk.Frame(parent, bg='white', relief=tk.FLAT, bd=0,
                       highlightbackground='#ecf0f1', highlightthickness=1)
        card.pack(side=tk.LEFT, padx=10, pady=5, fill=tk.BOTH, expand=True)

        # Title
        tk.Label(card, text=title, font=('Segoe UI', 11, 'bold'),
                bg='white', fg='#2c3e50', pady=10).pack()

        # Create bar chart
        fig = Figure(figsize=(4.5, 3.5), dpi=90)
        fig.patch.set_facecolor('white')
        ax = fig.add_subplot(111)

        if data:
            clients = [fix_hebrew(d['client_name'][:18]) for d in reversed(data)]
            amounts = [d['total'] for d in reversed(data)]

            # Create gradient colors
            n = len(amounts)
            gradient_colors = [plt.cm.Blues(0.4 + 0.5 * i / n) if color == '#3498db'
                              else plt.cm.Greens(0.4 + 0.5 * i / n) if color == '#27ae60'
                              else plt.cm.Purples(0.4 + 0.5 * i / n)
                              for i in range(n)]

            bars = ax.barh(clients, amounts, color=gradient_colors, edgecolor='white', height=0.7)

            # Add value labels with better formatting
            max_val = max(amounts) if amounts else 1
            for bar, amount in zip(bars, amounts):
                width = bar.get_width()
                ax.text(width + max_val*0.02, bar.get_y() + bar.get_height()/2,
                       f'₪{amount:,.0f}', ha='left', va='center', fontsize=8,
                       color='#2c3e50', fontweight='bold')

            ax.set_xlim(0, max_val * 1.25)
            ax.tick_params(axis='y', labelsize=9)
            ax.tick_params(axis='x', labelsize=8)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.spines['left'].set_color('#ecf0f1')
            ax.spines['bottom'].set_color('#ecf0f1')
        else:
            ax.text(0.5, 0.5, fix_hebrew('אין נתונים'), ha='center', va='center',
                   fontsize=12, transform=ax.transAxes, color='#7f8c8d')

        ax.set_facecolor('white')
        fig.tight_layout()

        canvas_widget = FigureCanvasTkAgg(fig, card)
        canvas_widget.draw()
        canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.dashboard_canvases.append(canvas_widget)

    def create_audit_tax_dashboard(self):
        """Create audit and tax tracking dashboard - Modern design"""
        canvas = tk.Canvas(self.audit_tax_dashboard_frame, bg=self.dashboard_colors['background'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.audit_tax_dashboard_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=self.dashboard_colors['background'])

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self.audit_tax_scrollable_frame = scrollable_frame

        # Get data
        audit_counts = self.db.get_audit_status_counts()
        tax_counts = self.db.get_tax_status_counts()

        # Section 1: Audit Tracking
        section_header = tk.Frame(scrollable_frame, bg='#8e44ad')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="📋 מעקב ביקורת", font=('Segoe UI', 12, 'bold'),
                bg='#8e44ad', fg='white', padx=15, pady=8).pack(anchor='w')

        # Audit metrics
        audit_metrics = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        audit_metrics.pack(fill=tk.X, padx=15, pady=5)

        total_audit = audit_counts['total']
        self.create_metric_card(audit_metrics, "סה״כ לקוחות", str(total_audit), None, '#8e44ad', '👥')
        self.create_metric_card(audit_metrics, "התקבל חומר", str(audit_counts['material_received']),
                               f"{(audit_counts['material_received']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#27ae60', '✓')
        self.create_metric_card(audit_metrics, "נשלחה טיוטא", str(audit_counts['draft_sent']),
                               f"{(audit_counts['draft_sent']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#3498db', '📄')
        self.create_metric_card(audit_metrics, "דוח חתום", str(audit_counts['report_signed']),
                               f"{(audit_counts['report_signed']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#27ae60', '✔')

        # Audit charts row
        audit_charts = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        audit_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_status_donut(audit_charts, "התחלת ביקורת",
                                audit_counts['material_received'], audit_counts['material_not_received'])
        self.create_status_donut(audit_charts, "שליחת טיוטא",
                                audit_counts['draft_sent'], audit_counts['draft_not_sent'])
        self.create_status_donut(audit_charts, "דוח כספי חתום",
                                audit_counts['report_signed'], audit_counts['report_not_signed'])

        # Section 2: Tax Tracking
        section_header2 = tk.Frame(scrollable_frame, bg='#e67e22')
        section_header2.pack(fill=tk.X, padx=15, pady=(20, 10))
        tk.Label(section_header2, text="📝 מעקב מס", font=('Segoe UI', 12, 'bold'),
                bg='#e67e22', fg='white', padx=15, pady=8).pack(anchor='w')

        # Tax metrics
        tax_metrics = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        tax_metrics.pack(fill=tk.X, padx=15, pady=5)

        total_tax = tax_counts['total']
        self.create_metric_card(tax_metrics, "סה״כ לקוחות", str(total_tax), None, '#e67e22', '👥')
        self.create_metric_card(tax_metrics, "התקבל מעובד", str(tax_counts['received_from_employee_yes']),
                               f"{(tax_counts['received_from_employee_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#27ae60', '📥')
        self.create_metric_card(tax_metrics, "עבר לקרן", str(tax_counts['keren_yes']),
                               f"{(tax_counts['keren_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#3498db', '🏦')
        self.create_metric_card(tax_metrics, "נשלח לסיגל", str(tax_counts['sent_to_sigal_yes']),
                               f"{(tax_counts['sent_to_sigal_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#9b59b6', '📤')

        # Tax charts row
        tax_charts = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        tax_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_status_donut(tax_charts, "התקבל מעובד",
                                tax_counts['received_from_employee_yes'], tax_counts['received_from_employee_no'])
        self.create_status_donut(tax_charts, "עבר לקרן",
                                tax_counts['keren_yes'], tax_counts['keren_no'])
        self.create_status_donut(tax_charts, "נשלח לחתימה",
                                tax_counts['sent_for_signature_yes'], tax_counts['sent_for_signature_no'])
        self.create_status_donut(tax_charts, "נשלח לסיגל",
                                tax_counts['sent_to_sigal_yes'], tax_counts['sent_to_sigal_no'])

    def create_status_donut(self, parent, title, yes_count, no_count):
        """Create a modern status donut chart"""
        card = tk.Frame(parent, bg='white', relief=tk.FLAT, bd=0,
                       highlightbackground='#ecf0f1', highlightthickness=1)
        card.pack(side=tk.LEFT, padx=8, pady=5, fill=tk.BOTH, expand=True)

        # Title
        tk.Label(card, text=title, font=('Segoe UI', 10, 'bold'),
                bg='white', fg='#2c3e50', pady=8).pack()

        total = yes_count + no_count

        # Create donut chart
        fig = Figure(figsize=(2.5, 2.3), dpi=90)
        fig.patch.set_facecolor('white')
        ax = fig.add_subplot(111)

        if total > 0:
            sizes = [yes_count, no_count]
            colors = ['#27ae60', '#e74c3c']

            wedges, texts, autotexts = ax.pie(sizes, colors=colors,
                                              autopct='%1.0f%%', startangle=90,
                                              pctdistance=0.75,
                                              wedgeprops=dict(width=0.5, edgecolor='white'))

            # Center text with total
            ax.text(0, 0, str(total), ha='center', va='center',
                   fontsize=14, fontweight='bold', color='#2c3e50')

            for autotext in autotexts:
                autotext.set_fontsize(8)
                autotext.set_fontweight('bold')
                autotext.set_color('white')
        else:
            # No data - show clean message without confusing axes
            ax.text(0.5, 0.5, fix_hebrew('אין נתונים'), ha='center', va='center',
                   fontsize=11, fontweight='bold', color='#bdc3c7', transform=ax.transAxes)
            ax.axis('off')  # Hide axes when no data

        ax.axis('equal') if total > 0 else None
        fig.tight_layout()

        canvas_widget = FigureCanvasTkAgg(fig, card)
        canvas_widget.draw()
        canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=3, pady=3)
        self.dashboard_canvases.append(canvas_widget)

    def create_hours_dashboard(self):
        """Create work hours dashboard - Modern design"""
        canvas = tk.Canvas(self.hours_dashboard_frame, bg=self.dashboard_colors['background'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.hours_dashboard_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=self.dashboard_colors['background'])

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self.hours_scrollable_frame = scrollable_frame

        # Get data
        hours_data = self.db.get_work_hours_summary_by_client()

        # Convert to decimal hours
        for item in hours_data:
            total_mins = item['total_hours'] * 60 + item['total_minutes']
            item['decimal_hours'] = round(total_mins / 60, 2)

        hours_data.sort(key=lambda x: x['decimal_hours'], reverse=True)

        # Section header
        section_header = tk.Frame(scrollable_frame, bg='#16a085')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="⏱️ סיכום שעות עבודה", font=('Segoe UI', 12, 'bold'),
                bg='#16a085', fg='white', padx=15, pady=8).pack(anchor='w')

        # Calculate totals
        total_hours = sum(d['decimal_hours'] for d in hours_data)
        total_clients = len(hours_data)
        avg_hours = total_hours / total_clients if total_clients > 0 else 0

        # Metrics row
        metrics_frame = tk.Frame(scrollable_frame, bg=self.dashboard_colors['background'])
        metrics_frame.pack(fill=tk.X, padx=15, pady=5)

        self.create_metric_card(metrics_frame, "סה״כ שעות", f"{total_hours:,.1f}", None, '#16a085', '⏱️')
        self.create_metric_card(metrics_frame, "מספר לקוחות", str(total_clients), None, '#3498db', '👥')
        self.create_metric_card(metrics_frame, "ממוצע ללקוח", f"{avg_hours:.1f}", None, '#9b59b6', '📊')

        # Chart frame
        chart_card = tk.Frame(scrollable_frame, bg='white', relief=tk.FLAT, bd=0,
                             highlightbackground='#ecf0f1', highlightthickness=1)
        chart_card.pack(fill=tk.X, padx=15, pady=15)

        tk.Label(chart_card, text="Top 15 לקוחות לפי שעות עבודה",
                font=('Segoe UI', 11, 'bold'), bg='white', fg='#2c3e50', pady=10).pack()

        # Create bar chart
        fig = Figure(figsize=(10, max(5, len(hours_data[:15]) * 0.35)), dpi=90)
        fig.patch.set_facecolor('white')
        ax = fig.add_subplot(111)

        top_15 = hours_data[:15]
        if top_15:
            clients = [fix_hebrew(d['client_name'][:22]) for d in reversed(top_15)]
            hours_vals = [d['decimal_hours'] for d in reversed(top_15)]

            # Gradient colors
            n = len(hours_vals)
            colors = [plt.cm.Greens(0.4 + 0.5 * i / n) for i in range(n)]

            bars = ax.barh(clients, hours_vals, color=colors, edgecolor='white', height=0.7)

            max_val = max(hours_vals)
            for bar, hrs in zip(bars, hours_vals):
                width = bar.get_width()
                ax.text(width + max_val*0.02, bar.get_y() + bar.get_height()/2,
                       f'{hrs:.1f}', ha='left', va='center', fontsize=9,
                       color='#2c3e50', fontweight='bold')

            ax.set_xlim(0, max_val * 1.3)
            ax.tick_params(axis='y', labelsize=9)
            ax.tick_params(axis='x', labelsize=8)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.spines['left'].set_color('#ecf0f1')
            ax.spines['bottom'].set_color('#ecf0f1')
        else:
            ax.text(0.5, 0.5, fix_hebrew('אין נתונים'), ha='center', va='center',
                   fontsize=12, transform=ax.transAxes, color='#7f8c8d')

        ax.set_facecolor('white')
        fig.tight_layout()

        canvas_widget = FigureCanvasTkAgg(fig, chart_card)
        canvas_widget.draw()
        canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.dashboard_canvases.append(canvas_widget)

        # Summary table
        table_frame = tk.LabelFrame(scrollable_frame, text="טבלת סיכום שעות",
                                    font=('Segoe UI', 11, 'bold'),
                                    bg='white', fg='#2c3e50')
        table_frame.pack(fill=tk.X, padx=20, pady=15)

        # Create treeview for summary
        columns = ('client_name', 'client_number', 'hours', 'minutes', 'total_hours', 'records')
        tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=10)

        tree.heading('client_name', text='שם לקוח')
        tree.heading('client_number', text='מספר לקוח')
        tree.heading('hours', text='שעות')
        tree.heading('minutes', text='דקות')
        tree.heading('total_hours', text='סה"כ שעות')
        tree.heading('records', text='רשומות')

        tree.column('client_name', width=200)
        tree.column('client_number', width=100)
        tree.column('hours', width=80)
        tree.column('minutes', width=80)
        tree.column('total_hours', width=100)
        tree.column('records', width=80)

        for item in hours_data:
            tree.insert('', tk.END, values=(
                item['client_name'],
                item['client_number'],
                item['total_hours'],
                item['total_minutes'],
                f"{item['decimal_hours']:.2f}",
                item['record_count']
            ))

        tree.pack(fill=tk.X, padx=10, pady=10)

        # Add scrollbar to tree
        tree_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=tree_scrollbar.set)
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def refresh_dashboard(self):
        """Refresh all dashboard charts with new data - Modern design"""
        # Clear old canvases
        for canvas in self.dashboard_canvases:
            try:
                canvas.get_tk_widget().destroy()
            except:
                pass
        self.dashboard_canvases = []

        # Destroy old scrollable frames content
        for widget in self.billing_scrollable_frame.winfo_children():
            widget.destroy()
        for widget in self.audit_tax_scrollable_frame.winfo_children():
            widget.destroy()
        for widget in self.hours_scrollable_frame.winfo_children():
            widget.destroy()

        # ===== BILLING DASHBOARD =====
        billing_summary = self.db.get_billing_summary()
        month_summary = self.db.get_current_month_billing_summary()
        clients_data = self.db.get_billing_by_client(friends_only=False)[:10]
        friends_data = self.db.get_billing_by_client(friends_only=True)[:10]
        month_clients = self.db.get_current_month_billing_by_client(friends_only=False)[:10]
        month_friends = self.db.get_current_month_billing_by_client(friends_only=True)[:10]

        # Section 1: Cumulative billing
        section_header = tk.Frame(self.billing_scrollable_frame, bg='#3498db')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="💰 חיובים מצטברים", font=('Segoe UI', 12, 'bold'),
                bg='#3498db', fg='white', padx=15, pady=8).pack(anchor='w')

        # Metrics
        metrics_frame = tk.Frame(self.billing_scrollable_frame, bg=self.dashboard_colors['background'])
        metrics_frame.pack(fill=tk.X, padx=15, pady=5)

        total_billing = billing_summary['total']
        self.create_metric_card(metrics_frame, "סה״כ חיובים", f"₪{total_billing:,.0f}", None, '#3498db', '💰')
        self.create_metric_card(metrics_frame, "חיובי לקוחות", f"₪{billing_summary['clients_total']:,.0f}", None, '#2ecc71', '👤')
        self.create_metric_card(metrics_frame, "חיובי חברים", f"₪{billing_summary['friends_total']:,.0f}", None, '#9b59b6', '👥')

        # Charts row
        charts_frame = tk.Frame(self.billing_scrollable_frame, bg=self.dashboard_colors['background'])
        charts_frame.pack(fill=tk.X, padx=15, pady=10)

        self.create_donut_chart(charts_frame, billing_summary['clients_total'], billing_summary['friends_total'],
                               "חלוקת חיובים מצטברים", ['#3498db', '#9b59b6'], ['לקוחות', 'חברים'])
        self.create_billing_bar(charts_frame, clients_data, "Top 10 לקוחות - מצטבר", '#3498db')

        # Section 2: Current month
        section_header2 = tk.Frame(self.billing_scrollable_frame, bg='#27ae60')
        section_header2.pack(fill=tk.X, padx=15, pady=(20, 10))
        month_label = month_summary.get('month', datetime.now().strftime('%Y-%m'))
        tk.Label(section_header2, text=f"📅 חודש נוכחי ({month_label})", font=('Segoe UI', 12, 'bold'),
                bg='#27ae60', fg='white', padx=15, pady=8).pack(anchor='w')

        # Month metrics
        month_metrics = tk.Frame(self.billing_scrollable_frame, bg=self.dashboard_colors['background'])
        month_metrics.pack(fill=tk.X, padx=15, pady=5)

        month_total = month_summary['total']
        self.create_metric_card(month_metrics, "סה״כ חודש נוכחי", f"₪{month_total:,.0f}", None, '#27ae60', '📊')
        self.create_metric_card(month_metrics, "לקוחות - חודש", f"₪{month_summary['clients_total']:,.0f}", None, '#2ecc71', '👤')
        self.create_metric_card(month_metrics, "חברים - חודש", f"₪{month_summary['friends_total']:,.0f}", None, '#f39c12', '👥')

        # Month charts
        month_charts = tk.Frame(self.billing_scrollable_frame, bg=self.dashboard_colors['background'])
        month_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_donut_chart(month_charts, month_summary['clients_total'], month_summary['friends_total'],
                               "חלוקת חיובים - חודש נוכחי", ['#27ae60', '#f39c12'], ['לקוחות', 'חברים'])
        self.create_billing_bar(month_charts, month_clients, "Top 10 לקוחות - חודש נוכחי", '#27ae60')

        # ===== AUDIT/TAX DASHBOARD =====
        audit_counts = self.db.get_audit_status_counts()
        tax_counts = self.db.get_tax_status_counts()

        # Section 1: Audit Tracking
        section_header = tk.Frame(self.audit_tax_scrollable_frame, bg='#8e44ad')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="📋 מעקב ביקורת", font=('Segoe UI', 12, 'bold'),
                bg='#8e44ad', fg='white', padx=15, pady=8).pack(anchor='w')

        # Audit metrics
        audit_metrics = tk.Frame(self.audit_tax_scrollable_frame, bg=self.dashboard_colors['background'])
        audit_metrics.pack(fill=tk.X, padx=15, pady=5)

        total_audit = audit_counts['total']
        self.create_metric_card(audit_metrics, "סה״כ לקוחות", str(total_audit), None, '#8e44ad', '👥')
        self.create_metric_card(audit_metrics, "התקבל חומר", str(audit_counts['material_received']),
                               f"{(audit_counts['material_received']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#27ae60', '✓')
        self.create_metric_card(audit_metrics, "נשלחה טיוטא", str(audit_counts['draft_sent']),
                               f"{(audit_counts['draft_sent']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#3498db', '📄')
        self.create_metric_card(audit_metrics, "דוח חתום", str(audit_counts['report_signed']),
                               f"{(audit_counts['report_signed']/total_audit*100):.0f}%" if total_audit > 0 else "0%", '#27ae60', '✔')

        # Audit charts row
        audit_charts = tk.Frame(self.audit_tax_scrollable_frame, bg=self.dashboard_colors['background'])
        audit_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_status_donut(audit_charts, "התחלת ביקורת",
                                audit_counts['material_received'], audit_counts['material_not_received'])
        self.create_status_donut(audit_charts, "שליחת טיוטא",
                                audit_counts['draft_sent'], audit_counts['draft_not_sent'])
        self.create_status_donut(audit_charts, "דוח כספי חתום",
                                audit_counts['report_signed'], audit_counts['report_not_signed'])

        # Section 2: Tax Tracking
        section_header2 = tk.Frame(self.audit_tax_scrollable_frame, bg='#e67e22')
        section_header2.pack(fill=tk.X, padx=15, pady=(20, 10))
        tk.Label(section_header2, text="📝 מעקב מס", font=('Segoe UI', 12, 'bold'),
                bg='#e67e22', fg='white', padx=15, pady=8).pack(anchor='w')

        # Tax metrics
        tax_metrics = tk.Frame(self.audit_tax_scrollable_frame, bg=self.dashboard_colors['background'])
        tax_metrics.pack(fill=tk.X, padx=15, pady=5)

        total_tax = tax_counts['total']
        self.create_metric_card(tax_metrics, "סה״כ לקוחות", str(total_tax), None, '#e67e22', '👥')
        self.create_metric_card(tax_metrics, "התקבל מעובד", str(tax_counts['received_from_employee_yes']),
                               f"{(tax_counts['received_from_employee_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#27ae60', '📥')
        self.create_metric_card(tax_metrics, "עבר לקרן", str(tax_counts['keren_yes']),
                               f"{(tax_counts['keren_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#3498db', '🏦')
        self.create_metric_card(tax_metrics, "נשלח לסיגל", str(tax_counts['sent_to_sigal_yes']),
                               f"{(tax_counts['sent_to_sigal_yes']/total_tax*100):.0f}%" if total_tax > 0 else "0%", '#9b59b6', '📤')

        # Tax charts row
        tax_charts = tk.Frame(self.audit_tax_scrollable_frame, bg=self.dashboard_colors['background'])
        tax_charts.pack(fill=tk.X, padx=15, pady=10)

        self.create_status_donut(tax_charts, "התקבל מעובד",
                                tax_counts['received_from_employee_yes'], tax_counts['received_from_employee_no'])
        self.create_status_donut(tax_charts, "עבר לקרן",
                                tax_counts['keren_yes'], tax_counts['keren_no'])
        self.create_status_donut(tax_charts, "נשלח לחתימה",
                                tax_counts['sent_for_signature_yes'], tax_counts['sent_for_signature_no'])
        self.create_status_donut(tax_charts, "נשלח לסיגל",
                                tax_counts['sent_to_sigal_yes'], tax_counts['sent_to_sigal_no'])

        # ===== HOURS DASHBOARD =====
        hours_data = self.db.get_work_hours_summary_by_client()
        for item in hours_data:
            total_mins = item['total_hours'] * 60 + item['total_minutes']
            item['decimal_hours'] = round(total_mins / 60, 2)
        hours_data.sort(key=lambda x: x['decimal_hours'], reverse=True)

        # Section header
        section_header = tk.Frame(self.hours_scrollable_frame, bg='#16a085')
        section_header.pack(fill=tk.X, padx=15, pady=(15, 10))
        tk.Label(section_header, text="⏱️ סיכום שעות עבודה", font=('Segoe UI', 12, 'bold'),
                bg='#16a085', fg='white', padx=15, pady=8).pack(anchor='w')

        # Calculate totals
        total_hours = sum(d['decimal_hours'] for d in hours_data)
        total_clients = len(hours_data)
        avg_hours = total_hours / total_clients if total_clients > 0 else 0

        # Metrics row
        metrics_frame = tk.Frame(self.hours_scrollable_frame, bg=self.dashboard_colors['background'])
        metrics_frame.pack(fill=tk.X, padx=15, pady=5)

        self.create_metric_card(metrics_frame, "סה״כ שעות", f"{total_hours:,.1f}", None, '#16a085', '⏱️')
        self.create_metric_card(metrics_frame, "מספר לקוחות", str(total_clients), None, '#3498db', '👥')
        self.create_metric_card(metrics_frame, "ממוצע ללקוח", f"{avg_hours:.1f}", None, '#9b59b6', '📊')

        # Chart frame
        chart_card = tk.Frame(self.hours_scrollable_frame, bg='white', relief=tk.FLAT, bd=0,
                             highlightbackground='#ecf0f1', highlightthickness=1)
        chart_card.pack(fill=tk.X, padx=15, pady=15)

        tk.Label(chart_card, text="Top 15 לקוחות לפי שעות עבודה",
                font=('Segoe UI', 11, 'bold'), bg='white', fg='#2c3e50', pady=10).pack()

        # Create bar chart
        fig = Figure(figsize=(10, max(5, len(hours_data[:15]) * 0.35)), dpi=90)
        fig.patch.set_facecolor('white')
        ax = fig.add_subplot(111)

        top_15 = hours_data[:15]
        if top_15:
            clients = [fix_hebrew(d['client_name'][:22]) for d in reversed(top_15)]
            hours_vals = [d['decimal_hours'] for d in reversed(top_15)]

            # Gradient colors
            n = len(hours_vals)
            colors = [plt.cm.Greens(0.4 + 0.5 * i / n) for i in range(n)]

            bars = ax.barh(clients, hours_vals, color=colors, edgecolor='white', height=0.7)

            max_val = max(hours_vals)
            for bar, hrs in zip(bars, hours_vals):
                width = bar.get_width()
                ax.text(width + max_val*0.02, bar.get_y() + bar.get_height()/2,
                       f'{hrs:.1f}', ha='left', va='center', fontsize=9,
                       color='#2c3e50', fontweight='bold')

            ax.set_xlim(0, max_val * 1.3)
            ax.tick_params(axis='y', labelsize=9)
            ax.tick_params(axis='x', labelsize=8)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.spines['left'].set_color('#ecf0f1')
            ax.spines['bottom'].set_color('#ecf0f1')
        else:
            ax.text(0.5, 0.5, fix_hebrew('אין נתונים'), ha='center', va='center',
                   fontsize=12, transform=ax.transAxes, color='#7f8c8d')

        ax.set_facecolor('white')
        fig.tight_layout()

        canvas_widget = FigureCanvasTkAgg(fig, chart_card)
        canvas_widget.draw()
        canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.dashboard_canvases.append(canvas_widget)

        # Summary table
        table_frame = tk.LabelFrame(self.hours_scrollable_frame, text="טבלת סיכום שעות",
                                    font=('Segoe UI', 11, 'bold'), bg='white', fg='#2c3e50')
        table_frame.pack(fill=tk.X, padx=20, pady=15)

        columns = ('client_name', 'client_number', 'hours', 'minutes', 'total_hours', 'records')
        tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=10)
        tree.heading('client_name', text='שם לקוח')
        tree.heading('client_number', text='מספר לקוח')
        tree.heading('hours', text='שעות')
        tree.heading('minutes', text='דקות')
        tree.heading('total_hours', text='סה"כ שעות')
        tree.heading('records', text='רשומות')
        tree.column('client_name', width=200)
        tree.column('client_number', width=100)
        tree.column('hours', width=80)
        tree.column('minutes', width=80)
        tree.column('total_hours', width=100)
        tree.column('records', width=80)

        for item in hours_data:
            tree.insert('', tk.END, values=(
                item['client_name'], item['client_number'],
                item['total_hours'], item['total_minutes'],
                f"{item['decimal_hours']:.2f}", item['record_count']
            ))
        tree.pack(fill=tk.X, padx=10, pady=10)

        # Add scrollbar to tree
        tree_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=tree_scrollbar.set)
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        messagebox.showinfo("רענון", "הדשבורד עודכן בהצלחה!")

    def on_closing(self):
        """Handle window close event"""
        self.reminder_thread_running = False
        self.root.destroy()


def main():
    """Main application entry point"""
    root = tk.Tk()
    app = AdvancedBillingApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
