import tkinter as tk
from tkinter import ttk, messagebox
import os
import subprocess

# Import your modules
from smart_value.tools import stock_monitor
from smart_value.tools.update import model_update
from smart_value.tools.model_new import new_stock_model
from smart_value.tools.find_docs import models_folder
from smart_value.tools.level2_screener import update_level2_screener
from smart_value.tools.bank_monitor import main as bank_monitor_main


def update_screener(sheet_name, root, status_var):
    """Update the specified screener and reflect the status in the GUI."""
    try:
        status_var.set(f"Updating {sheet_name}...")
        root.update_idletasks()  # Force GUI update

        update_level2_screener(sheet_name)

        status_var.set(f"{sheet_name} updated successfully")
        messagebox.showinfo("Success", f"{sheet_name} updated successfully", parent=root)
    except Exception as e:
        messagebox.showerror("Error", f"Failed to update {sheet_name}:\n{str(e)}", parent=root)
        status_var.set(f"Update failed for {sheet_name}")


def run_bank_monitor(root, status_var):
    """Run the bank monitor."""
    try:
        status_var.set("Updating bank stock prices...")
        root.update_idletasks()

        bank_monitor_main()

        status_var.set("Bank monitor updated successfully")
        messagebox.showinfo("Success", "Bank stock prices updated successfully", parent=root)
    except Exception as e:
        messagebox.showerror("Error", f"Bank monitor update failed:\n{str(e)}", parent=root)
        status_var.set("Bank monitor update failed")


def update_model(root, status_var):
    """Update all existing stock models."""
    try:
        status_var.set("Updating models...")
        root.update_idletasks()

        model_update.update_models()

        status_var.set("Model update completed successfully")
        messagebox.showinfo("Success", "All models updated successfully", parent=root)
    except Exception as e:
        messagebox.showerror("Error", f"Model update failed:\n{str(e)}", parent=root)
        status_var.set("Model update failed")


def create_model(root, symbol_var, status_var):
    """Create a new stock model."""
    symbol = symbol_var.get().strip().upper()
    if not symbol:
        messagebox.showwarning("Input Error", "Please enter a stock symbol", parent=root)
        return

    try:
        status_var.set(f"Creating model for {symbol}...")
        root.update_idletasks()

        new_stock_model(symbol)

        status_var.set(f"Model created for {symbol}")
        messagebox.showinfo("Success", f"New model created successfully for {symbol}", parent=root)
        symbol_var.set("")  # Clear input after success
    except Exception as e:
        messagebox.showerror("Error", f"Failed to create model for {symbol}:\n{str(e)}", parent=root)
        status_var.set("Model creation failed")


def invest_proc():
    """Launch the Invest_Proc GUI application."""
    root = tk.Tk()
    root.title("Invest_Proc - Investment Automation")
    root.geometry("820x580")
    root.resizable(True, True)

    # Color scheme (Coinbase-inspired)
    coinbase_blue = "#0052FF"
    white = "#FFFFFF"
    dark_gray = "#1F2529"
    light_gray = "#F7F9FA"

    # Styles
    style = ttk.Style()
    style.theme_use('clam')

    style.configure('TFrame', background=white)
    style.configure('TLabel', background=white, foreground=dark_gray, font=('Segoe UI', 10))
    style.configure('Header.TLabel', font=('Segoe UI', 12, 'bold'), foreground=dark_gray)
    style.configure('TButton', background=coinbase_blue, foreground=white,
                    font=('Segoe UI', 10, 'bold'), borderwidth=0, focusthickness=0)
    style.map('TButton', background=[('active', '#0035CC')])
    style.configure('Status.TLabel', font=('Segoe UI', 9), foreground="#69737D")

    # Main container
    main_container = ttk.Frame(root, padding=20)
    main_container.pack(fill='both', expand=True)

    # Variables
    symbol_var = tk.StringVar()
    status_var = tk.StringVar(value="Ready")

    # === Screener Updates ===
    screener_frame = ttk.LabelFrame(main_container, text="Screener Updates", padding=15)
    screener_frame.pack(fill='x', pady=(0, 15))

    ttk.Label(screener_frame, text="Update Market Screeners", style='Header.TLabel').pack(anchor='w', pady=(0, 8))

    screener_buttons = [
        ('HK Screener', 'hk_screener'),
        ('CN Screener', 'cn_screener'),
        ('US Screener', 'us_screener')
    ]

    btn_frame = ttk.Frame(screener_frame)
    btn_frame.pack(fill='x')
    for i, (btn_text, sheet_name) in enumerate(screener_buttons):
        ttk.Button(
            btn_frame,
            text=btn_text,
            command=lambda sn=sheet_name: update_screener(sn, root, status_var)
        ).grid(row=0, column=i, padx=5, sticky='ew')
    btn_frame.columnconfigure((0, 1, 2), weight=1)

    # === Model Operations ===
    ops_frame = ttk.LabelFrame(main_container, text="Model Operations", padding=15)
    ops_frame.pack(fill='x', pady=(0, 15))

    ttk.Label(ops_frame, text="Stock Model Tools", style='Header.TLabel').pack(anchor='w', pady=(0, 8))

    btn_ops = ttk.Frame(ops_frame)
    btn_ops.pack(fill='x')

    ttk.Button(btn_ops, text="Update All Models",
               command=lambda: update_model(root, status_var)).grid(row=0, column=0, padx=5, sticky='ew')
    ttk.Button(btn_ops, text="Full Monitor Update",
               command=lambda: stock_monitor.update_monitor(False)).grid(row=0, column=1, padx=5, sticky='ew')
    ttk.Button(btn_ops, text="Quick Monitor Update",
               command=lambda: stock_monitor.update_monitor(True)).grid(row=0, column=2, padx=5, sticky='ew')
    ttk.Button(btn_ops, text="Update Bank Prices",
               command=lambda: run_bank_monitor(root, status_var)).grid(row=0, column=3, padx=5, sticky='ew')

    for i in range(4):
        btn_ops.columnconfigure(i, weight=1)

    # === New Model Creation ===
    new_model_frame = ttk.LabelFrame(main_container, text="New Model Creation", padding=15)
    new_model_frame.pack(fill='x', pady=(0, 15))

    ttk.Label(new_model_frame, text="Stock Symbol:", font=('Segoe UI', 10)).grid(row=0, column=0, sticky='w', pady=5)
    ttk.Entry(new_model_frame, textvariable=symbol_var, width=15, font=('Segoe UI', 10)).grid(row=0, column=1, padx=10,
                                                                                              pady=5, sticky='w')
    ttk.Button(new_model_frame, text="Create New Model",
               command=lambda: create_model(root, symbol_var, status_var)).grid(row=0, column=2, padx=10, pady=5)

    # === Status Bar ===
    status_bar = ttk.Frame(main_container)
    status_bar.pack(fill='x', side='bottom', pady=(10, 0))
    ttk.Label(status_bar, textvariable=status_var, style='Status.TLabel').pack(side='left')

    # === Open Folder Button ===
    def open_models_folder():
        path = models_folder.resolve()
        try:
            if os.name == 'nt':  # Windows
                os.startfile(str(path))
            elif os.name == 'posix':
                if hasattr(os, 'uname') and os.uname().sysname == 'Darwin':  # macOS
                    subprocess.run(['open', str(path)])
                else:  # Linux
                    subprocess.run(['xdg-open', str(path)])
            else:
                messagebox.showwarning("Unsupported OS", "Opening folders is not supported on this OS.", parent=root)
        except Exception as e:
            messagebox.showerror("Error", f"Could not open folder:\n{e}", parent=root)

    ttk.Button(main_container, text="📁 Open Models Folder",
               command=open_models_folder).pack(pady=10)

    root.mainloop()


if __name__ == "__main__":
    invest_proc()
