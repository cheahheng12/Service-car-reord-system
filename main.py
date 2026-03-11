import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
from tkcalendar import DateEntry
from datetime import date
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas
import tempfile
import os
import webbrowser
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
import tkinter.font as tkfont
import calendar
import sys
import os
import pandas as pd

root = tk.Tk()
root.title('Daily Sales Report System')

# --- Dynamic window sizing based on screen size ---
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
# Use 90% of screen size, but not less than 600x400
win_width = max(int(screen_width * 0.9), 600)
win_height = max(int(screen_height * 0.9), 400)
# Center the window
x = (screen_width - win_width) // 2
y = (screen_height - win_height) // 2
root.geometry(f'{win_width}x{win_height}+{x}+{y}')
root.resizable(True, True)

# --- Responsive scaling factor ---
# Reference width: 1280px (scale=1.0), scale down for smaller screens, up for larger
scale_factor = min(win_width / 1280, 1.2)  # cap at 1.2 for very large screens

if getattr(sys, 'frozen', False):
    # If running as a PyInstaller bundle
    icon_path = os.path.join(sys._MEIPASS, 'car-repair.ico')
else:
    # If running as a script
    icon_path = 'car-repair.ico'
root.iconbitmap(icon_path)

# --- Database setup (existing code) ---
conn = sqlite3.connect('sales.db')
cursor = conn.cursor()
# Add deposit and cost columns if not exists
cursor.execute("""
CREATE TABLE IF NOT EXISTS sales (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT NOT NULL,
    car_number_plate TEXT NOT NULL,
    car TEXT NOT NULL,
    model TEXT NOT NULL,
    repair_product_item TEXT NOT NULL,
    total_sales REAL NOT NULL,
    pay_method TEXT NOT NULL
)
""")
# Check if deposit and cost columns exist, add if not
cursor.execute("PRAGMA table_info(sales)")
columns = [col[1] for col in cursor.fetchall()]
if 'deposit' not in columns:
    cursor.execute('ALTER TABLE sales ADD COLUMN deposit REAL')
if 'cost' not in columns:
    cursor.execute('ALTER TABLE sales ADD COLUMN cost REAL')
conn.commit()
conn.close()

# --- GUI setup ---
# Remove or comment out the old hardcoded geometry line
# root.geometry('950x650')

# --- Modern UI Styling ---
accent_color = '#1976d2'
light_bg = '#f7fafd'
form_bg = '#e3eafc'
header_fg = '#fff'
header_bg = accent_color

root.configure(bg=light_bg)

# Set default font with scaling
base_font_size = int(11 * scale_factor)
default_font = tkfont.nametofont('TkDefaultFont')
default_font.configure(family='Segoe UI', size=base_font_size)
root.option_add('*Font', default_font)

# --- Header/Title ---
header_frame = tk.Frame(root, bg=header_bg, height=int(60*scale_factor))
header_frame.pack(fill='x')
header_label = tk.Label(header_frame, text='Daily Sales Report System', bg=header_bg, fg=header_fg, font=('Segoe UI', int(20*scale_factor), 'bold'), pady=int(10*scale_factor))
header_label.pack(pady=int(5*scale_factor))

# --- Add scrollable main content area ---
main_canvas = tk.Canvas(root, bg=light_bg, highlightthickness=0)
main_scrollbar = tk.Scrollbar(root, orient='vertical', command=main_canvas.yview)
main_canvas.configure(yscrollcommand=main_scrollbar.set)
main_canvas.pack(side='left', fill='both', expand=True)
main_scrollbar.pack(side='right', fill='y')
main_content_frame = tk.Frame(main_canvas, bg=light_bg)
main_content_frame_id = main_canvas.create_window((0, 0), window=main_content_frame, anchor='nw')
main_content_frame.bind('<Configure>', lambda e: main_canvas.configure(scrollregion=main_canvas.bbox('all')))
main_canvas.bind('<Configure>', lambda e: main_canvas.itemconfig(main_content_frame_id, width=e.width))

# --- Mouse wheel scrolling for canvas ---
def _on_mousewheel(event):
    if event.num == 5 or event.delta == -120:
        main_canvas.yview_scroll(1, 'units')
    elif event.num == 4 or event.delta == 120:
        main_canvas.yview_scroll(-1, 'units')
main_canvas.bind_all('<MouseWheel>', _on_mousewheel)  # Windows/Mac
main_canvas.bind_all('<Button-4>', _on_mousewheel)    # Linux scroll up
main_canvas.bind_all('<Button-5>', _on_mousewheel)    # Linux scroll down

# --- Export all data to Excel ---
def export_all_to_excel(dialog=None):
    try:
        conn = sqlite3.connect('sales.db')
        df = pd.read_sql_query('SELECT date, car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method FROM sales', conn)
        conn.close()
        if df.empty:
            messagebox.showinfo('Export', 'No sales records to export.')
            return
        from tkinter.filedialog import asksaveasfilename
        from datetime import date
        today_str = date.today().strftime('%Y-%m-%d')
        default_filename = f'{today_str}_data.xlsx'
        file_path = asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel files', '*.xlsx')], title='Save Excel File', initialfile=default_filename)
        if not file_path:
            return
        df.to_excel(file_path, index=False)
        messagebox.showinfo('Export', f'Sales data exported to {file_path}')
        if dialog:
            dialog.destroy()
    except Exception as e:
        messagebox.showerror('Export Error', f'Failed to export Excel: {e}')

# Reminder: You need to install pandas and openpyxl for Excel export to work.
# Run: pip install pandas openpyxl

# Add Export/Import Data button at the top left
export_import_btn = tk.Button(header_frame, text='Export/Import Data', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#b6f0ff', relief='groove', bd=1, activebackground='#e3f2fd')
export_import_btn.place(x=int(10*scale_factor), y=int(10*scale_factor))

# Add Find Car Plate button at the top right
find_car_plate_btn = tk.Button(header_frame, text='Find Car Plate', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#ffe066', relief='groove', bd=1, activebackground='#fffde7')
find_car_plate_btn.place(relx=1.0, x=-int(160*scale_factor), y=int(10*scale_factor), anchor='ne')

# --- Update Find Car Plate popup to show deposit ---
def find_car_plate():
    plate = simpledialog.askstring('Find Car Plate', 'Enter car number plate:', parent=root)
    if not plate:
        return
    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        cursor.execute('''SELECT date, car_number_plate, car, model, repair_product_item, total_sales, pay_method FROM sales WHERE car_number_plate = ?''', (plate.strip(),))
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showinfo('No Results', f'No records found for car number plate: {plate}')
            return
        # Show results in a popup window
        result_win = tk.Toplevel(root)
        result_win.title(f'Records for {plate}')
        result_win.geometry('1000x450')
        tk.Label(result_win, text=f'Records for Car Number Plate: {plate}', font=('Segoe UI', int(14*scale_factor), 'bold')).pack(pady=int(10*scale_factor))
        table_frame = tk.Frame(result_win)
        table_frame.pack(padx=int(10*scale_factor), pady=int(5*scale_factor), fill='both', expand=True)
        columns = ('date', 'car_number_plate', 'car', 'model', 'repair_product_item', 'total_sales', 'pay_method')
        tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=8)
        for col in columns:
            tree.heading(col, text=col.replace('_', ' ').title())
            tree.column(col, width=int(120*scale_factor), anchor='center')
        tree.pack(side='left', fill='both', expand=True)
        scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        for row in rows:
            display_row = list(row)
            # Format total_sales with RM
            display_row[5] = f'RM {float(display_row[5]):.2f}'
            tree.insert('', tk.END, values=display_row)
        # Add area to show repair product items for selected record
        items_label = tk.Label(result_win, text='Repair Product Items:', font=('Segoe UI', int(12*scale_factor), 'bold'))
        items_label.pack(pady=int(10*scale_factor), padx=int(10*scale_factor))
        items_frame = tk.Frame(result_win)
        items_frame.pack(padx=int(10*scale_factor), pady=int(10*scale_factor), fill='x')
        items_listbox = tk.Listbox(items_frame, height=5, width=int(80*scale_factor), font=('Segoe UI', int(11*scale_factor)), bg='#fff')
        items_listbox.pack(side='left', fill='x', expand=True)
        items_scrollbar = tk.Scrollbar(items_frame, orient='vertical', command=items_listbox.yview)
        items_listbox.config(yscrollcommand=items_scrollbar.set)
        items_scrollbar.pack(side='right', fill='y')
        def on_tree_select(event):
            selected = tree.selection()
            if not selected:
                return
            record = tree.item(selected[0])['values']
            items_listbox.delete(0, tk.END)
            items = str(record[4]).split(', ')
            for item in items:
                items_listbox.insert(tk.END, item)
        tree.bind('<<TreeviewSelect>>', on_tree_select)
        # Auto-select first row if exists
        if tree.get_children():
            tree.selection_set(tree.get_children()[0])
            tree.event_generate('<<TreeviewSelect>>')
        tk.Button(result_win, text='Close', command=result_win.destroy, font=('Segoe UI', int(10*scale_factor))).pack(pady=int(10*scale_factor))
    except Exception as e:
        messagebox.showerror('Database Error', f'Failed to search: {e}')

find_car_plate_btn.config(command=find_car_plate)

# --- Import data from Excel ---
def import_from_excel(dialog=None):
    try:
        from tkinter.filedialog import askopenfilename
        file_path = askopenfilename(filetypes=[('Excel files', '*.xlsx;*.xls')], title='Select Excel File')
        if not file_path:
            return
        df = pd.read_excel(file_path)
        # Only keep columns that match the DB (ignore id if present)
        expected_cols = ['date', 'car_number_plate', 'car', 'model', 'repair_product_item', 'total_sales', 'cost', 'pay_method']
        missing_cols = [col for col in expected_cols if col not in df.columns]
        if missing_cols:
            messagebox.showerror('Import Error', f'Missing columns in Excel: {missing_cols}')
            return
        df = df[expected_cols]
        # Insert into DB, skip duplicates
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        inserted = 0
        skipped = 0
        for _, row in df.iterrows():
            try:
                # Check for duplicate
                cursor.execute('''SELECT COUNT(*) FROM sales WHERE date=? AND car_number_plate=? AND car=? AND model=? AND repair_product_item=? AND total_sales=? AND cost=? AND pay_method=?''',
                    (row['date'], row['car_number_plate'], row['car'], row['model'], row['repair_product_item'], float(row['total_sales']), float(row['cost']), row['pay_method']))
                if cursor.fetchone()[0] > 0:
                    skipped += 1
                    continue
                cursor.execute('''INSERT INTO sales (date, car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method) VALUES (?, ?, ?, ?, ?, ?, ?, ?)''',
                    (row['date'], row['car_number_plate'], row['car'], row['model'], row['repair_product_item'], float(row['total_sales']), float(row['cost']), row['pay_method']))
                inserted += 1
            except Exception as e:
                # Skip problematic rows
                continue
        conn.commit()
        conn.close()
        view_records()
        messagebox.showinfo('Import', f'Imported {inserted} records from Excel. Skipped {skipped} duplicates.')
        if dialog:
            dialog.destroy()
    except Exception as e:
        messagebox.showerror('Import Error', f'Failed to import Excel: {e}')

def show_export_import_dialog():
    dialog = tk.Toplevel(root)
    dialog.title('Export/Import Data')
    dialog.geometry('300x150')
    dialog.resizable(False, False)
    tk.Label(dialog, text='Data Management', font=('Segoe UI', int(13*scale_factor), 'bold')).pack(pady=int(12*scale_factor))
    export_btn = tk.Button(dialog, text='Export as Excel', font=('Segoe UI', int(11*scale_factor), 'bold'), bg='#b6d4fe', relief='groove', bd=1, activebackground='#e3f2fd', width=int(18*scale_factor), command=lambda: export_all_to_excel(dialog))
    export_btn.pack(pady=int(8*scale_factor))
    import_btn = tk.Button(dialog, text='Import from Excel', font=('Segoe UI', int(11*scale_factor), 'bold'), bg='#b6d4fe', relief='groove', bd=1, activebackground='#e3f2fd', width=int(18*scale_factor), command=lambda: import_from_excel(dialog))
    import_btn.pack(pady=int(2*scale_factor))
    tk.Button(dialog, text='Close', command=dialog.destroy, font=('Segoe UI', int(10*scale_factor))).pack(pady=int(10*scale_factor))

export_import_btn.config(command=show_export_import_dialog)

# --- Date Picker ---
date_frame = tk.Frame(main_content_frame, bg=light_bg)
date_frame.pack(pady=(int(18*scale_factor), int(8*scale_factor)))
date_label = tk.Label(date_frame, text='Select Date:', bg=light_bg, font=('Segoe UI', int(12*scale_factor), 'bold'))
date_label.pack(side='left', padx=int(5*scale_factor))
selected_date = tk.StringVar(value=date.today().strftime('%Y-%m-%d'))
date_picker = DateEntry(date_frame, textvariable=selected_date, date_pattern='yyyy-mm-dd', font=('Segoe UI', int(12*scale_factor)), background=accent_color, foreground='white', borderwidth=2, maxdate=date.today())
date_picker.pack(side='left', padx=int(5*scale_factor))

# --- Table (Treeview) Styling ---
style = ttk.Style()
style.theme_use('default')
style.configure('Treeview',
    background=light_bg,
    foreground='#222',
    rowheight=int(28*scale_factor),
    fieldbackground=light_bg,
    font=('Segoe UI', int(11*scale_factor)))
style.configure('Treeview.Heading',
    background=accent_color,
    foreground='white',
    font=('Segoe UI', int(12*scale_factor), 'bold'))
style.map('Treeview', background=[('selected', '#bbdefb')])

# --- Table (Treeview) ---
table_frame = tk.LabelFrame(main_content_frame, text='Sales Records', padx=int(10*scale_factor), pady=int(10*scale_factor), bg=light_bg, font=('Segoe UI', int(12*scale_factor), 'bold'), fg=accent_color, bd=2, relief='groove', labelanchor='n')
table_frame.pack(pady=int(10*scale_factor), fill='x', padx=int(18*scale_factor))
columns = ('no', 'car_number_plate', 'car_brand', 'model', 'repair_product_item', 'sales', 'cost', 'pay_method')
tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=8, style='Treeview')
for col in columns:
    if col == 'no':
        tree.heading(col, text='No.')
        tree.column(col, width=int(50*scale_factor), anchor='center')
    elif col == 'car_brand':
        tree.heading(col, text='Car Brand')
        tree.column(col, width=int(120*scale_factor), anchor='center')
    elif col == 'sales':
        tree.heading(col, text='Sales')
        tree.column(col, width=int(120*scale_factor), anchor='center')
    elif col == 'cost':
        tree.heading(col, text='Cost')
        tree.column(col, width=int(120*scale_factor), anchor='center')
    else:
        tree.heading(col, text=col.replace('_', ' ').title())
        tree.column(col, width=int(120*scale_factor), anchor='center')
tree.pack(side='left', fill='x', expand=True)

scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=tree.yview)
tree.configure(yscroll=scrollbar.set)
scrollbar.pack(side='right', fill='y')

# --- Edit/Delete Buttons ---
table_btn_frame = tk.Frame(main_content_frame, bg=light_bg)
table_btn_frame.pack(pady=int(5*scale_factor))
edit_btn = tk.Button(table_btn_frame, text='Edit', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#ffe066', relief='groove', bd=1, activebackground='#fffde7')
edit_btn.pack(side='left', padx=int(10*scale_factor))
delete_btn = tk.Button(table_btn_frame, text='Delete', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#f8d7da', relief='groove', bd=1, activebackground='#fff')
delete_btn.pack(side='left', padx=int(10*scale_factor))

# --- Update View Details popup to show deposit ---
def view_details():
    selected = tree.selection()
    if not selected:
        messagebox.showwarning('Selection Error', 'Please select a sales record to view details.')
        return
    record = tree.item(selected[0])['values']
    detail_win = tk.Toplevel(root)
    detail_win.title('Sales Record Details')
    detail_win.resizable(True, True)
    header = tk.Label(detail_win, text='Sales Record Details', font=('Segoe UI', int(14*scale_factor), 'bold'))
    header.pack(pady=int(12*scale_factor), padx=int(10*scale_factor))

    # Table for main details with scrollbar
    details_frame = tk.Frame(detail_win)
    details_frame.pack(pady=int(5*scale_factor), padx=int(10*scale_factor), fill='x')
    details_columns = ('Field', 'Value')
    details_tree = ttk.Treeview(details_frame, columns=details_columns, show='headings', height=9)
    details_tree.heading('Field', text='Field')
    details_tree.heading('Value', text='Value')
    details_tree.column('Field', width=int(140*scale_factor), anchor='e')
    details_tree.column('Value', width=int(320*scale_factor), anchor='w')
    details_tree.pack(side='left', fill='x', expand=True)
    details_scroll = ttk.Scrollbar(details_frame, orient='vertical', command=details_tree.yview)
    details_tree.configure(yscroll=details_scroll.set)
    details_scroll.pack(side='right', fill='y')
    sales_val = record[5]
    cost_val = record[6]
    earning_val = 0.0
    try:
        earning_val = float(str(sales_val).replace('RM ','')) - float(str(cost_val).replace('RM ',''))
    except:
        earning_val = 0.0
    details = [
        ('Date', selected_date.get()),
        ('Car Number Plate', record[1]),
        ('Car Brand', record[2]),
        ('Model', record[3]),
        ('Sales', f'RM {sales_val}' if not str(sales_val).startswith('RM') else sales_val),
        ('Cost', f'RM {cost_val}' if not str(cost_val).startswith('RM') else cost_val),
        ('Earning', f'RM {earning_val:.2f}'),
        ('Pay Method', record[7]),
    ]
    for field, value in details:
        details_tree.insert('', 'end', values=(field, value))

    # Table for repair product items with scrollbar
    items_label = tk.Label(detail_win, text='Repair Product Items', font=('Segoe UI', int(12*scale_factor), 'bold'))
    items_label.pack(pady=int(16*scale_factor), padx=int(10*scale_factor))
    items_frame = tk.Frame(detail_win)
    items_frame.pack(pady=int(2*scale_factor), padx=int(10*scale_factor), fill='x')
    items_tree = ttk.Treeview(items_frame, columns=('No', 'Item'), show='headings', height=5)
    items_tree.heading('No', text='No.')
    items_tree.heading('Item', text='Item')
    items_tree.column('No', width=int(40*scale_factor), anchor='center')
    items_tree.column('Item', width=int(400*scale_factor), anchor='w')
    items_tree.pack(side='left', fill='x', expand=True)
    items_scroll = ttk.Scrollbar(items_frame, orient='vertical', command=items_tree.yview)
    items_tree.configure(yscroll=items_scroll.set)
    items_scroll.pack(side='right', fill='y')
    items = str(record[4]).split(', ')
    for idx, item in enumerate(items, 1):
        items_tree.insert('', 'end', values=(idx, item))

    tk.Button(detail_win, text='Close', command=detail_win.destroy, font=('Segoe UI', int(10*scale_factor))).pack(pady=int(15*scale_factor))

view_details_btn = tk.Button(
    table_btn_frame,
    text='View Details',
    font=('Segoe UI', int(10*scale_factor), 'bold'),
    bg='#b6f0ff',
    relief='groove',
    bd=1,
    activebackground='#e3f2fd',
    command=view_details
)
view_details_btn.pack(side='left', padx=int(10*scale_factor))

# --- Form to Add New Record ---
form_frame = tk.LabelFrame(main_content_frame, text='Add New Sales Record', padx=int(18*scale_factor), pady=int(12*scale_factor), bg=form_bg, font=('Segoe UI', int(12*scale_factor), 'bold'), fg=accent_color, bd=2, relief='groove', labelanchor='n')
form_frame.pack(pady=int(16*scale_factor), fill='x', padx=int(18*scale_factor))

# Validation function for sales entry
sales_validate_cmd = root.register(lambda P: (P == '' or (P.replace('.', '', 1).isdigit() and P.count('.') <= 1)))

car_fields = ['Car Number Plate', 'Car Brand', 'Model', 'Sales', 'Cost', 'Pay Method']
car_entries = {}
for i, field in enumerate(car_fields):
    label = tk.Label(form_frame, text=field+':', bg=form_bg, font=('Segoe UI', int(11*scale_factor), 'bold'))
    label.grid(row=i, column=0, sticky='e', padx=int(8*scale_factor), pady=int(6*scale_factor))
    if field == 'Pay Method':
        entry = ttk.Combobox(form_frame, values=['Cash', 'Card', 'E-wallet', 'Bank'], font=('Segoe UI', int(11*scale_factor)))
        entry.current(0)
    elif field == 'Sales' or field == 'Cost':
        entry = tk.Entry(form_frame, font=('Segoe UI', int(11*scale_factor)), validate='key', validatecommand=(sales_validate_cmd, '%P'))
    else:
        entry = tk.Entry(form_frame, font=('Segoe UI', int(11*scale_factor)))
    entry.grid(row=i, column=1, padx=int(8*scale_factor), pady=int(6*scale_factor), sticky='w')
    car_entries[field] = entry

item_label = tk.Label(form_frame, text='Repair Product Item:', bg=form_bg, font=('Segoe UI', int(11*scale_factor), 'bold'))
item_label.grid(row=0, column=2, sticky='e', padx=int(8*scale_factor), pady=int(6*scale_factor))
item_entry = tk.Entry(form_frame, font=('Segoe UI', int(11*scale_factor)), width=int(25*scale_factor))
item_entry.grid(row=0, column=3, padx=int(8*scale_factor), pady=int(6*scale_factor), sticky='w')

# Button frame for Add, Edit, Delete Item
item_btn_frame = tk.Frame(form_frame, bg=form_bg)
item_btn_frame.grid(row=0, column=4, rowspan=1, padx=int(8*scale_factor), pady=int(6*scale_factor), sticky='w')
add_item_btn = tk.Button(item_btn_frame, text='Add Item', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#d1e7dd', relief='groove', bd=1, activebackground='#e3fcec')
add_item_btn.pack(side='left', padx=(0, int(4*scale_factor)))
edit_item_btn = tk.Button(item_btn_frame, text='Edit Item', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#ffe066', relief='groove', bd=1, activebackground='#fffde7')
edit_item_btn.pack(side='left', padx=(0, int(4*scale_factor)))
delete_item_btn = tk.Button(item_btn_frame, text='Delete Item', font=('Segoe UI', int(10*scale_factor), 'bold'), bg='#f8d7da', relief='groove', bd=1, activebackground='#fff')
delete_item_btn.pack(side='left')

# Add scrollbar for items_listbox
items_listbox_frame = tk.Frame(form_frame, bg=form_bg)
items_listbox_frame.grid(row=1, column=3, rowspan=4, padx=int(8*scale_factor), pady=int(6*scale_factor), sticky='w')
items_listbox = tk.Listbox(items_listbox_frame, height=5, width=int(40*scale_factor), font=('Segoe UI', int(11*scale_factor)), bg='#fff', yscrollcommand=lambda f, l: items_scrollbar.set(f, l))
items_listbox.pack(side='left', fill='y')
items_scrollbar = tk.Scrollbar(items_listbox_frame, orient='vertical', command=items_listbox.yview)
items_scrollbar.pack(side='right', fill='y')

# Store items in a list
repair_items = []

def add_item():
    item = item_entry.get().strip()
    if item:
        repair_items.append(item)
        items_listbox.insert(tk.END, item)
        item_entry.delete(0, tk.END)
    else:
        messagebox.showwarning('Input Error', 'Please enter a repair product item.')

def edit_item():
    selected = items_listbox.curselection()
    if not selected:
        messagebox.showwarning('Selection Error', 'Please select an item to edit.')
        return
    idx = selected[0]
    current_value = repair_items[idx]
    # Ask user for new value
    new_value = simpledialog.askstring('Edit Item', 'Edit repair product item:', initialvalue=current_value, parent=root)
    if new_value is not None and new_value.strip() != '':
        repair_items[idx] = new_value.strip()
        items_listbox.delete(idx)
        items_listbox.insert(idx, new_value.strip())
        items_listbox.selection_set(idx)
    else:
        messagebox.showwarning('Input Error', 'Item cannot be empty.')

def delete_item():
    selected = items_listbox.curselection()
    if selected:
        idx = selected[0]
        items_listbox.delete(idx)
        del repair_items[idx]
    else:
        messagebox.showwarning('Selection Error', 'Please select an item to delete.')

add_item_btn.config(command=add_item)
edit_item_btn.config(command=edit_item)
delete_item_btn.config(command=delete_item)

# --- Edit/Delete Functions ---
editing_record_id = None # Global variable to store the ID of the record being edited

# Store the mapping from row index to database id
row_id_map = []

def delete_record():
    selected = tree.selection()
    if not selected:
        messagebox.showwarning('Selection Error', 'Please select a sales record to delete.')
        return
    idx = tree.index(selected[0])
    record_id = row_id_map[idx]
    confirm = messagebox.askyesno('Confirm Delete', 'Are you sure you want to delete this sales record?')
    if confirm:
        try:
            conn = sqlite3.connect('sales.db')
            cursor = conn.cursor()
            cursor.execute('DELETE FROM sales WHERE id = ?', (record_id,))
            conn.commit()
            conn.close()
            view_records()
            messagebox.showinfo('Success', 'Sales record deleted successfully!')
        except Exception as e:
            messagebox.showerror('Database Error', f'Failed to delete record: {e}')

def edit_record():
    global editing_record_id
    selected = tree.selection()
    if not selected:
        messagebox.showwarning('Selection Error', 'Please select a sales record to edit.')
        return
    idx = tree.index(selected[0])
    record = tree.item(selected[0])['values']
    editing_record_id = row_id_map[idx]
    # Load record into form
    car_entries['Car Number Plate'].delete(0, tk.END)
    car_entries['Car Number Plate'].insert(0, record[1])
    car_entries['Car Brand'].delete(0, tk.END)
    car_entries['Car Brand'].insert(0, record[2])
    car_entries['Model'].delete(0, tk.END)
    car_entries['Model'].insert(0, record[3])
    car_entries['Sales'].delete(0, tk.END)
    sales_value = record[5]
    if isinstance(sales_value, str) and sales_value.startswith('RM '):
        sales_value = sales_value[3:]
    car_entries['Sales'].insert(0, sales_value)
    car_entries['Cost'].delete(0, tk.END)
    cost_value = record[6]
    if isinstance(cost_value, str) and cost_value.startswith('RM '):
        cost_value = cost_value[3:]
    car_entries['Cost'].insert(0, cost_value)
    car_entries['Pay Method'].set(record[7])
    # Load repair items
    items_listbox.delete(0, tk.END)
    repair_items.clear()
    for item in str(record[4]).split(', '):
        repair_items.append(item)
        items_listbox.insert(tk.END, item)

edit_btn.config(command=edit_record)
delete_btn.config(command=delete_record)

# --- Button Handlers (placeholders) ---
def add_record():
    global editing_record_id
    # Get form values
    car_number_plate = car_entries['Car Number Plate'].get().strip()
    car_brand = car_entries['Car Brand'].get().strip()
    model = car_entries['Model'].get().strip()
    total_sales = car_entries['Sales'].get().strip()
    cost = car_entries['Cost'].get().strip()
    pay_method = car_entries['Pay Method'].get().strip()
    record_date = selected_date.get()

    # Validation
    if not (car_number_plate and car_brand and model and total_sales and cost and pay_method):
        messagebox.showwarning('Input Error', 'Please fill in all car details.')
        return
    if not repair_items:
        messagebox.showwarning('Input Error', 'Please add at least one repair product item.')
        return
    try:
        total_sales_val = float(total_sales)
        cost_val = float(cost)
    except ValueError:
        messagebox.showwarning('Input Error', 'Total Sales and Cost must be numbers.')
        return

    # Join all repair items into a single string
    repair_items_str = ', '.join(repair_items)

    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        if editing_record_id:
            # Update existing record
            cursor.execute('''
                UPDATE sales SET date=?, car_number_plate=?, car=?, model=?, repair_product_item=?, total_sales=?, cost=?, pay_method=?
                WHERE id=?
            ''', (record_date, car_number_plate, car_brand, model, repair_items_str, total_sales_val, cost_val, pay_method, editing_record_id))
            messagebox.showinfo('Success', 'Sales record updated successfully!')
            editing_record_id = None
        else:
            # Insert new record
            cursor.execute('''
                INSERT INTO sales (date, car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ''', (record_date, car_number_plate, car_brand, model, repair_items_str, total_sales_val, cost_val, pay_method))
            messagebox.showinfo('Success', 'Sales record added successfully!')
        conn.commit()
        conn.close()
        # Clear form
        for entry in car_entries.values():
            entry.delete(0, tk.END)
        car_entries['Pay Method'].current(0)
        items_listbox.delete(0, tk.END)
        repair_items.clear()
        view_records()
    except Exception as e:
        messagebox.showerror('Database Error', f'Failed to save record: {e}')

def view_records():
    global row_id_map
    # Clear the table
    for row in tree.get_children():
        tree.delete(row)
    row_id_map = []
    # Fetch records for the selected date
    record_date = selected_date.get()
    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        cursor.execute('''
            SELECT id, car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method
            FROM sales WHERE date = ?
        ''', (record_date,))
        rows = cursor.fetchall()
        conn.close()
        total_sales_sum = 0.0
        total_cost_sum = 0.0
        for idx, row in enumerate(rows, 1):
            sales_val = float(row[5])
            cost_val = float(row[6]) if row[6] is not None else 0.0
            total_sales_sum += sales_val
            total_cost_sum += cost_val
            display_row = (idx, row[1], row[2], row[3], row[4], f'RM {sales_val:.2f}', f'RM {cost_val:.2f}', row[7])
            tree.insert('', tk.END, values=display_row)
            row_id_map.append(row[0])  # Store the id for each row
        # Add total sales, total cost, and total earning rows if there are records
        if rows:
            tree.insert('', tk.END, values=('', '', '', '', 'Total Sales:', f'RM {total_sales_sum:.2f}', '', ''), tags=('total_sales',))
            tree.insert('', tk.END, values=('', '', '', '', 'Total Cost:', '', f'RM {total_cost_sum:.2f}', ''), tags=('total_cost',))
            tree.insert('', tk.END, values=('', '', '', '', 'Total Earning:', f'RM {(total_sales_sum-total_cost_sum):.2f}', '', ''), tags=('total_earning',))
            tree.tag_configure('total_sales', font=('Segoe UI', int(12*scale_factor), 'bold'), background='#e3eafc')
            tree.tag_configure('total_cost', font=('Segoe UI', int(12*scale_factor), 'bold'), background='#e3eafc')
            tree.tag_configure('total_earning', font=('Segoe UI', int(12*scale_factor), 'bold'), background='#d1e7dd')
    except Exception as e:
        messagebox.showerror('Database Error', f'Failed to load records: {e}')

def print_report():
    messagebox.showinfo('Info', 'Print/Export functionality will be implemented soon.')

# --- Export as PDF ---
def export_pdf(date_str):
    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        cursor.execute('''
            SELECT car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method
            FROM sales WHERE date = ?
        ''', (date_str,))
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showinfo('Export', 'No sales records to export for this date.')
            return
        from tkinter.filedialog import asksaveasfilename
        file_path = asksaveasfilename(defaultextension='.pdf', filetypes=[('PDF files', '*.pdf')], title='Save PDF')
        if not file_path:
            return
        doc = SimpleDocTemplate(file_path, pagesize=landscape(A4))
        elements = []
        styles = getSampleStyleSheet()
        elements.append(Paragraph(f'Sales Report for {date_str}', styles['Title']))
        elements.append(Spacer(1, 12))
        data = [['No.', 'Car Number Plate', 'Car Brand', 'Model', 'Repair Product Item', 'Sales', 'Cost', 'Pay Method']]
        total_sales_sum = 0.0
        total_cost_sum = 0.0
        for idx, row in enumerate(rows, 1):
            sales_val = float(row[4]) if row[4] is not None else 0.0
            cost_val = float(row[5]) if row[5] is not None else 0.0
            total_sales_sum += sales_val
            total_cost_sum += cost_val
            wrapped_item = Paragraph(str(row[3]), styles['Normal'])
            data.append([idx, row[0], row[1], row[2], wrapped_item, f'RM {sales_val:.2f}', f'RM {cost_val:.2f}', row[6]])
        # Add total sales row
        data.append(['', '', '', '', 'Total Sales:', f'RM {total_sales_sum:.2f}', f'RM {total_cost_sum:.2f}', ''])
        data.append(['', '', '', '', 'Total Earning:', f'RM {(total_sales_sum-total_cost_sum):.2f}', '', ''])
        # Adjusted column widths for landscape
        col_widths = [30, 70, 60, 60, 180, 60, 60, 60]
        table = Table(data, colWidths=col_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.whitesmoke, colors.lightgrey]),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
            ('BACKGROUND', (0, -1), (-1, -1), colors.lavender),
        ]))
        elements.append(table)
        doc.build(elements)
        messagebox.showinfo('Export', f'Sales report exported to {file_path}')
    except Exception as e:
        messagebox.showerror('Export Error', f'Failed to export PDF: {e}')

# --- Print Function ---
def print_records(date_str):
    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        cursor.execute('''
            SELECT car_number_plate, car, model, repair_product_item, total_sales, cost, pay_method
            FROM sales WHERE date = ?
        ''', (date_str,))
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            messagebox.showinfo('Print', 'No sales records to print for this date.')
            return
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmpfile:
            file_path = tmpfile.name
        doc = SimpleDocTemplate(file_path, pagesize=landscape(A4))
        elements = []
        styles = getSampleStyleSheet()
        elements.append(Paragraph(f'Sales Report for {date_str}', styles['Title']))
        elements.append(Spacer(1, 12))
        data = [['No.', 'Car Number Plate', 'Car Brand', 'Model', 'Repair Product Item', 'Sales', 'Cost', 'Pay Method']]
        total_sales_sum = 0.0
        total_cost_sum = 0.0
        for idx, row in enumerate(rows, 1):
            sales_val = float(row[4]) if row[4] is not None else 0.0
            cost_val = float(row[5]) if row[5] is not None else 0.0
            total_sales_sum += sales_val
            total_cost_sum += cost_val
            wrapped_item = Paragraph(str(row[3]), styles['Normal'])
            data.append([idx, row[0], row[1], row[2], wrapped_item, f'RM {sales_val:.2f}', f'RM {cost_val:.2f}', row[6]])
        # Add total sales row
        data.append(['', '', '', '', 'Total Sales:', f'RM {total_sales_sum:.2f}', f'RM {total_cost_sum:.2f}', ''])
        data.append(['', '', '', '', 'Total Earning:', f'RM {(total_sales_sum-total_cost_sum):.2f}', '', ''])
        # Adjusted column widths for landscape
        col_widths = [30, 70, 60, 60, 180, 60, 60, 60]
        table = Table(data, colWidths=col_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.whitesmoke, colors.lightgrey]),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
            ('BACKGROUND', (0, -1), (-1, -1), colors.lavender),
        ]))
        elements.append(table)
        doc.build(elements)
        webbrowser.open(file_path)
    except Exception as e:
        messagebox.showerror('Print Error', f'Failed to print: {e}')

def show_month_statement():
    # Ask user for year and month
    now = date.today()
    year = simpledialog.askinteger('Select Year', 'Enter year:', initialvalue=now.year, minvalue=2000, maxvalue=2100, parent=root)
    if not year:
        return
    month = simpledialog.askinteger('Select Month', 'Enter month (1-12):', initialvalue=now.month, minvalue=1, maxvalue=12, parent=root)
    if not month:
        return
    month_str = f'{month:02d}'
    # Query DB for daily totals in that month
    try:
        conn = sqlite3.connect('sales.db')
        cursor = conn.cursor()
        cursor.execute("""SELECT date, SUM(total_sales), SUM(cost) FROM sales WHERE strftime('%Y', date) = ? AND strftime('%m', date) = ? GROUP BY date ORDER BY date""", (str(year), month_str))
        rows = cursor.fetchall()
        conn.close()
        month_name = calendar.month_name[month]
        # Show in popup table
        statement_win = tk.Toplevel(root)
        statement_win.title(f'Monthly Statement - {month_name} {year}')
        statement_win.geometry('500x500')
        statement_win.resizable(True, True)
        tk.Label(statement_win, text=f'Monthly Statement for {month_name} {year}', font=('Segoe UI', int(14*scale_factor), 'bold')).pack(pady=int(10*scale_factor))
        table_frame = tk.Frame(statement_win)
        table_frame.pack(padx=int(10*scale_factor), pady=int(5*scale_factor), fill='both', expand=True)
        columns = ('date', 'total_sales', 'total_cost', 'earning')
        tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=12)
        tree.heading('date', text='Date')
        tree.heading('total_sales', text='Total Sales (RM)')
        tree.heading('total_cost', text='Total Cost (RM)')
        tree.heading('earning', text='Earning (RM)')
        tree.column('date', width=int(120*scale_factor), anchor='center')
        tree.column('total_sales', width=int(120*scale_factor), anchor='e')
        tree.column('total_cost', width=int(120*scale_factor), anchor='e')
        tree.column('earning', width=int(120*scale_factor), anchor='e')
        tree.pack(side='left', fill='both', expand=True)
        scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        month_total_sales = 0.0
        month_total_cost = 0.0
        for row in rows:
            sales_val = float(row[1]) if row[1] is not None else 0.0
            cost_val = float(row[2]) if row[2] is not None else 0.0
            earning_val = sales_val - cost_val
            tree.insert('', tk.END, values=(row[0], f'RM {sales_val:.2f}', f'RM {cost_val:.2f}', f'RM {earning_val:.2f}'))
            month_total_sales += sales_val
            month_total_cost += cost_val
        # Add total row
        tree.insert('', tk.END, values=('Total', f'RM {month_total_sales:.2f}', f'RM {month_total_cost:.2f}', f'RM {(month_total_sales-month_total_cost):.2f}'), tags=('total',))
        tree.tag_configure('total', font=('Segoe UI', int(12*scale_factor), 'bold'), background='#e3eafc')
        # Print button
        def print_monthly_statement():
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib import colors
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib.pagesizes import A4
            from reportlab.lib.units import mm
            import tempfile, webbrowser
            file_path = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf').name
            doc = SimpleDocTemplate(file_path, pagesize=A4)
            elements = []
            styles = getSampleStyleSheet()
            elements.append(Paragraph(f'Monthly Statement for {month_name} {year}', styles['Title']))
            elements.append(Spacer(1, 12))
            data = [['Date', 'Total Sales (RM)', 'Total Cost (RM)', 'Earning (RM)']]
            for row in rows:
                sales_val = float(row[1]) if row[1] is not None else 0.0
                cost_val = float(row[2]) if row[2] is not None else 0.0
                earning_val = sales_val - cost_val
                data.append([row[0], f'RM {sales_val:.2f}', f'RM {cost_val:.2f}', f'RM {earning_val:.2f}'])
            data.append(['Total', f'RM {month_total_sales:.2f}', f'RM {month_total_cost:.2f}', f'RM {(month_total_sales-month_total_cost):.2f}'])
            col_widths = [int(60*mm*scale_factor), int(40*mm*scale_factor), int(40*mm*scale_factor), int(40*mm*scale_factor)]
            table = Table(data, colWidths=col_widths, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 11),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
                ('BACKGROUND', (0, -1), (-1, -1), colors.lavender),
            ]))
            elements.append(table)
            doc.build(elements)
            webbrowser.open(file_path)
        print_btn = tk.Button(statement_win, text='Print', command=print_monthly_statement, font=('Segoe UI', int(11*scale_factor), 'bold'), bg='#b6d4fe', relief='groove', bd=1, activebackground='#e3f2fd')
        print_btn.pack(pady=int(12*scale_factor))
    except Exception as e:
        messagebox.showerror('Database Error', f'Failed to get month statement: {e}')

# --- Buttons ---
button_frame = tk.Frame(main_content_frame, bg=light_bg)
button_frame.pack(pady=int(16*scale_factor))
add_btn = tk.Button(button_frame, text='Add', command=add_record, font=('Segoe UI', int(12*scale_factor), 'bold'), bg=accent_color, fg='white', relief='groove', bd=1, activebackground='#1565c0')
add_btn.pack(side='left', padx=int(14*scale_factor))
print_btn = tk.Button(button_frame, text='Print', command=lambda: print_records(selected_date.get()), font=('Segoe UI', int(12*scale_factor), 'bold'), bg='#b6d4fe', relief='groove', bd=1, activebackground='#e3f2fd')
print_btn.pack(side='left', padx=int(14*scale_factor))
export_btn = tk.Button(button_frame, text='Export as PDF', command=lambda: export_pdf(selected_date.get()), font=('Segoe UI', int(12*scale_factor), 'bold'), bg='#b6d4fe', relief='groove', bd=1, activebackground='#e3f2fd')
export_btn.pack(side='left', padx=int(14*scale_factor))
month_btn = tk.Button(button_frame, text='Month Statement', command=show_month_statement, font=('Segoe UI', int(12*scale_factor), 'bold'), bg='#ffe066', relief='groove', bd=1, activebackground='#fffde7')
month_btn.pack(side='left', padx=int(14*scale_factor))

# --- Auto-refresh table on date change ---
def on_date_change(*args):
    view_records()
selected_date.trace_add('write', on_date_change)

view_records()
root.mainloop() 