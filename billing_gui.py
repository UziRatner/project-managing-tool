#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Professional GUI for Client Billing Management System
"""

import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import DateEntry
from datetime import datetime
from database import BillingDatabase


class BillingApp:
    """Main application for billing management"""

    def __init__(self, root):
        self.root = root
        self.root.title("מערכת ניהול חיובי לקוחות")
        self.root.geometry("900x700")
        self.root.configure(bg="#f0f0f0")

        # Initialize database
        self.db = BillingDatabase()

        # Configure style
        self.setup_styles()

        # Create main container
        self.main_container = ttk.Frame(root, padding="20")
        self.main_container.pack(fill=tk.BOTH, expand=True)

        # Create header
        self.create_header()

        # Create form
        self.create_form()

        # Create buttons
        self.create_buttons()

        # Create records view
        self.create_records_view()

        # Load existing records
        self.load_records()

    def setup_styles(self):
        """Configure ttk styles for professional look"""
        style = ttk.Style()
        style.theme_use('clam')

        # Configure colors
        style.configure('Header.TLabel',
                       font=('Segoe UI', 20, 'bold'),
                       background='#2c3e50',
                       foreground='white',
                       padding=15)

        style.configure('Title.TLabel',
                       font=('Segoe UI', 11, 'bold'),
                       background='#f0f0f0',
                       foreground='#2c3e50')

        style.configure('Field.TLabel',
                       font=('Segoe UI', 10),
                       background='#f0f0f0',
                       foreground='#34495e')

        style.configure('Primary.TButton',
                       font=('Segoe UI', 10, 'bold'),
                       background='#3498db',
                       foreground='white',
                       padding=10)

        style.configure('Success.TButton',
                       font=('Segoe UI', 10, 'bold'),
                       background='#27ae60',
                       foreground='white',
                       padding=10)

        style.configure('TEntry',
                       fieldbackground='white',
                       borderwidth=2)

        style.configure('TCombobox',
                       fieldbackground='white',
                       background='white')

    def create_header(self):
        """Create application header"""
        header_frame = tk.Frame(self.main_container, bg='#2c3e50')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        header_label = ttk.Label(header_frame,
                                text="מערכת ניהול חיובי לקוחות",
                                style='Header.TLabel')
        header_label.pack()

    def create_form(self):
        """Create the billing form"""
        # Initialize fields dictionary first
        self.fields = {}
        
        # Form container with border
        form_frame = tk.LabelFrame(self.main_container,
                                  text="טופס חיוב חדש",
                                  font=('Segoe UI', 11, 'bold'),
                                  bg='white',
                                  fg='#2c3e50',
                                  relief=tk.RIDGE,
                                  borderwidth=2,
                                  padx=20,
                                  pady=15)
        form_frame.pack(fill=tk.X, pady=(0, 20))

        # Date field
        self.create_field(form_frame, 0, "תאריך:", "date")

        # Client name field
        self.create_field(form_frame, 1, "שם לקוח:", "client_name")

        # Client number field
        self.create_field(form_frame, 2, "מספר לקוח:", "client_number")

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

        # Amount field (optional)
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
                            locale='he_IL',
                            firstweekday='sunday')
            field.set_date(datetime.now())
        else:
            field = ttk.Entry(parent, width=30, font=('Segoe UI', 10))

        field.grid(row=row, column=1, sticky=tk.W, pady=10)
        self.fields[field_name] = field

    def on_work_type_change(self, event=None):
        """Handle work type selection change"""
        # Clear dynamic frame
        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()

        work_type = self.work_type_var.get()

        if work_type == "חיוב לחברים":
            # Show friend name field
            ttk.Label(self.dynamic_frame,
                     text="שם החבר/ה:",
                     style='Field.TLabel').grid(row=0, column=0, sticky=tk.E, padx=(0, 10), pady=5)

            self.friend_name_entry = ttk.Entry(self.dynamic_frame,
                                              width=30,
                                              font=('Segoe UI', 10))
            self.friend_name_entry.grid(row=0, column=1, sticky=tk.W, pady=5)

        elif work_type == "חיוב ללקוח":
            # Show work description field
            ttk.Label(self.dynamic_frame,
                     text="סוג העבודה:",
                     style='Field.TLabel').grid(row=0, column=0, sticky=tk.E, padx=(0, 10), pady=5)

            self.work_desc_entry = ttk.Entry(self.dynamic_frame,
                                            width=30,
                                            font=('Segoe UI', 10))
            self.work_desc_entry.grid(row=0, column=1, sticky=tk.W, pady=5)

    def create_buttons(self):
        """Create action buttons"""
        button_frame = ttk.Frame(self.main_container)
        button_frame.pack(fill=tk.X, pady=(0, 20))

        # Save button
        save_btn = tk.Button(button_frame,
                           text="💾 שמור חיוב",
                           command=self.save_billing,
                           font=('Segoe UI', 11, 'bold'),
                           bg='#27ae60',
                           fg='white',
                           activebackground='#229954',
                           activeforeground='white',
                           relief=tk.RAISED,
                           borderwidth=2,
                           padx=20,
                           pady=10,
                           cursor='hand2')
        save_btn.pack(side=tk.RIGHT, padx=5)

        # Clear button
        clear_btn = tk.Button(button_frame,
                            text="🗑️ נקה טופס",
                            command=self.clear_form,
                            font=('Segoe UI', 11, 'bold'),
                            bg='#e74c3c',
                            fg='white',
                            activebackground='#c0392b',
                            activeforeground='white',
                            relief=tk.RAISED,
                            borderwidth=2,
                            padx=20,
                            pady=10,
                            cursor='hand2')
        clear_btn.pack(side=tk.RIGHT, padx=5)

    def create_records_view(self):
        """Create records display section"""
        records_frame = tk.LabelFrame(self.main_container,
                                     text="רשומות חיובים",
                                     font=('Segoe UI', 11, 'bold'),
                                     bg='white',
                                     fg='#2c3e50',
                                     relief=tk.RIDGE,
                                     borderwidth=2,
                                     padx=10,
                                     pady=10)
        records_frame.pack(fill=tk.BOTH, expand=True)

        # Create treeview with scrollbar
        tree_scroll = ttk.Scrollbar(records_frame)
        tree_scroll.pack(side=tk.LEFT, fill=tk.Y)

        self.records_tree = ttk.Treeview(records_frame,
                                        yscrollcommand=tree_scroll.set,
                                        selectmode='browse',
                                        height=10)
        self.records_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tree_scroll.config(command=self.records_tree.yview)

        # Define columns
        self.records_tree['columns'] = ('date', 'client', 'number', 'type', 'amount')

        # Format columns
        self.records_tree.column('#0', width=50, minwidth=50, anchor=tk.CENTER)
        self.records_tree.column('date', width=100, minwidth=100, anchor=tk.CENTER)
        self.records_tree.column('client', width=150, minwidth=100, anchor=tk.CENTER)
        self.records_tree.column('number', width=100, minwidth=80, anchor=tk.CENTER)
        self.records_tree.column('type', width=120, minwidth=100, anchor=tk.CENTER)
        self.records_tree.column('amount', width=100, minwidth=80, anchor=tk.CENTER)

        # Create headings
        self.records_tree.heading('#0', text='ID', anchor=tk.CENTER)
        self.records_tree.heading('date', text='תאריך', anchor=tk.CENTER)
        self.records_tree.heading('client', text='שם לקוח', anchor=tk.CENTER)
        self.records_tree.heading('number', text='מספר לקוח', anchor=tk.CENTER)
        self.records_tree.heading('type', text='סוג', anchor=tk.CENTER)
        self.records_tree.heading('amount', text='סכום (₪)', anchor=tk.CENTER)

        # Style treeview
        style = ttk.Style()
        style.configure('Treeview',
                       font=('Segoe UI', 9),
                       rowheight=25)
        style.configure('Treeview.Heading',
                       font=('Segoe UI', 10, 'bold'))

    def load_records(self):
        """Load all records from database"""
        # Clear existing items
        for item in self.records_tree.get_children():
            self.records_tree.delete(item)

        # Load from database
        billings = self.db.get_all_billings()

        for billing in billings:
            self.records_tree.insert('', tk.END,
                                   text=billing['id'],
                                   values=(
                                       billing['date'],
                                       billing['client_name'],
                                       billing['client_number'],
                                       billing['work_type'],
                                       f"{billing['amount']:.2f}" if billing['amount'] else ""
                                   ))

    def save_billing(self):
        """Save billing to database"""
        try:
            # Validate required fields
            date = self.fields['date'].get_date().strftime('%Y-%m-%d')
            client_name = self.fields['client_name'].get().strip()
            client_number = self.fields['client_number'].get().strip()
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

            # Get dynamic fields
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

            # Get optional fields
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

            # Refresh records and clear form
            self.load_records()
            self.clear_form()

        except ValueError as e:
            messagebox.showerror("שגיאה", f"שגיאה בסכום: {str(e)}")
        except Exception as e:
            messagebox.showerror("שגיאה", f"שגיאה בשמירת החיוב: {str(e)}")

    def clear_form(self):
        """Clear all form fields"""
        self.fields['date'].set_date(datetime.now())
        self.fields['client_name'].delete(0, tk.END)
        self.fields['client_number'].delete(0, tk.END)
        self.fields['amount'].delete(0, tk.END)
        self.work_type_var.set('')
        self.notes_text.delete("1.0", tk.END)

        # Clear dynamic frame
        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()


def main():
    """Main application entry point"""
    root = tk.Tk()
    app = BillingApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
