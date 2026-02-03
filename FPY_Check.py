import pyodbc
import pandas as pd
import configparser
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkcalendar import DateEntry

# Function to format date & time into SQL DateTime
def format_sql_datetime(date_str, hour, minute, second):
    return f"{date_str} {hour:02}:{minute:02}:{second:02}.000"

# Function to export data to Excel
def export_to_excel():
    pn = pn_var.get().strip()
    station = station_var.get().strip()
    status = status_var.get().strip()
    
    start_date = start_date_var.get()
    start_hour = int(start_hour_var.get())
    start_minute = int(start_minute_var.get())
    start_second = int(start_second_var.get())

    end_date = end_date_var.get()
    end_hour = int(end_hour_var.get())
    end_minute = int(end_minute_var.get())
    end_second = int(end_second_var.get())

    # Convert to SQL DateTime format
    start_datetime = format_sql_datetime(start_date, start_hour, start_minute, start_second)
    end_datetime = format_sql_datetime(end_date, end_hour, end_minute, end_second)

    # Connect to SQL Server
    SERVER = selected_value.get()
    conn_str = f'DRIVER={{SQL Server}};SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD}'
    conn_str2 = f'DRIVER={{SQL Server}};SERVER={SERVER};DATABASE={DATABASE2};UID={USERNAME};PWD={PASSWORD}'

    try:
        conn = pyodbc.connect(conn_str)
        conn2 = pyodbc.connect(conn_str2)
        cursor = conn.cursor()
        cursor2 = conn2.cursor()

        # Build SQL query dynamically
        query = "SELECT * FROM Testlog WHERE 1=1"
        params = []

        if pn:
            query += " AND PN = ?"
            params.append(pn)
        if station:
            query += " AND Station = ?"
            params.append(station)
        if status:
            query += " AND Status = ?"
            params.append(status)
        if start_datetime:
            query += " AND TestTime >= ?"
            params.append(start_datetime)
        if end_datetime:
            query += " AND TestTime <= ?"
            params.append(end_datetime)

        df = pd.read_sql(query, conn, params=params)  # Execute query
        df2 = pd.read_sql(query, conn2, params=params)  # Execute query
        df_combined = pd.concat([df, df2], ignore_index=True)

        # Check if data exists
        if df_combined.empty:
            messagebox.showwarning("Warning", "No matching data found!")
            return

        # Choose file location
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                 filetypes=[("Excel files", "*.xlsx")])
        if file_path:
            df_combined.to_excel(file_path, index=False, engine='openpyxl')
            messagebox.showinfo("Success", f"Data exported successfully to {file_path}")

    except Exception as e:
        messagebox.showerror("Error", f"Error: {e}")

    finally:
        conn.close()

# GUI setup
root = tk.Tk()
root.title("Export Data from SQL Server")
root.geometry("500x400")

choices = ["Server1", "Server2"]

# Tạo biến để lưu giá trị được chọn
selected_value = tk.StringVar()
tk.Label(root, text="Server:").grid(row=0, column=0, padx=10, pady=5, sticky="w")
combobox = ttk.Combobox(root, textvariable=selected_value, values=choices, state="readonly")
combobox.grid(row=0, column=1, padx=10, pady=5)
combobox.current(0)  # Chọn mặc định mục đầu tiên

DATABASE = 'test'
DATABASE2 = 'test'
USERNAME = 'test'
PASSWORD = 'test'

# PN
tk.Label(root, text="Part Number (PN):").grid(row=1, column=0, padx=10, pady=5, sticky="w")
pn_var = tk.StringVar()
ttk.Entry(root, textvariable=pn_var).grid(row=1, column=1, padx=10, pady=5)

# Station
tk.Label(root, text="Station:").grid(row=2, column=0, padx=10, pady=5, sticky="w")
station_var = tk.StringVar()
ttk.Entry(root, textvariable=station_var).grid(row=2, column=1, padx=10, pady=5)

# Status
tk.Label(root, text="Status:").grid(row=3, column=0, padx=10, pady=5, sticky="w")
status_var = tk.StringVar()
status_combobox = ttk.Combobox(root, textvariable=status_var, values=["PASS", "FAIL"], state="readonly")
status_combobox.grid(row=3, column=1, padx=10, pady=5)

# Start Date & Time
tk.Label(root, text="Start Date:").grid(row=4, column=0, padx=10, pady=5, sticky="w")
start_date_var = tk.StringVar()
start_date_entry = DateEntry(root, textvariable=start_date_var, date_pattern='yyyy-MM-dd')
start_date_entry.grid(row=4, column=1, padx=10, pady=5)

# Start Time (Hour, Minute, Second)
tk.Label(root, text="Start Time:").grid(row=5, column=0, padx=10, pady=5, sticky="w")
start_hour_var = tk.StringVar(value="00")
start_minute_var = tk.StringVar(value="00")
start_second_var = tk.StringVar(value="00")

ttk.Combobox(root, textvariable=start_hour_var, values=[f"{i:02}" for i in range(24)], width=3).grid(row=5, column=1, padx=2, pady=5, sticky="w")
ttk.Combobox(root, textvariable=start_minute_var, values=[f"{i:02}" for i in range(60)], width=3).grid(row=5, column=1, padx=40, pady=5, sticky="w")
ttk.Combobox(root, textvariable=start_second_var, values=[f"{i:02}" for i in range(60)], width=3).grid(row=5, column=1, padx=80, pady=5, sticky="w")

# End Date & Time
tk.Label(root, text="End Date:").grid(row=6, column=0, padx=10, pady=5, sticky="w")
end_date_var = tk.StringVar()
end_date_entry = DateEntry(root, textvariable=end_date_var, date_pattern='yyyy-MM-dd')
end_date_entry.grid(row=6, column=1, padx=10, pady=5)

# End Time (Hour, Minute, Second)
tk.Label(root, text="End Time:").grid(row=7, column=0, padx=10, pady=5, sticky="w")
end_hour_var = tk.StringVar(value="23")
end_minute_var = tk.StringVar(value="59")
end_second_var = tk.StringVar(value="59")

ttk.Combobox(root, textvariable=end_hour_var, values=[f"{i:02}" for i in range(24)], width=3).grid(row=7, column=1, padx=2, pady=5, sticky="w")
ttk.Combobox(root, textvariable=end_minute_var, values=[f"{i:02}" for i in range(60)], width=3).grid(row=7, column=1, padx=40, pady=5, sticky="w")
ttk.Combobox(root, textvariable=end_second_var, values=[f"{i:02}" for i in range(60)], width=3).grid(row=7, column=1, padx=80, pady=5, sticky="w")

# Export Button
ttk.Button(root, text="Export to Excel", command=export_to_excel).grid(row=8, column=0, columnspan=2, pady=20)

# Run application
root.mainloop()
