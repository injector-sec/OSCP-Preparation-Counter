#!/usr/bin/env python3
"""
OSCP Preparation Timer
A modern digital countdown timer for OSCP study sessions with Excel logging
"""

import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
import threading
import time
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os


class OSCPTimer:
    def __init__(self, root):
        self.root = root
        self.root.title("OSCP Preparation Timer")
        self.root.geometry("700x400")
        self.root.minsize(600, 350)
        
        # Subtle dark theme colors - less vibrant
        self.bg_dark = "#0a0a0a"          # Near black
        self.bg_medium = "#1a1a1a"        # Dark gray
        self.accent_border = "#2a2a2a"    # Subtle gray border
        self.text_green = "#00ff00"       # Classic green (running)
        self.text_red = "#ff0000"         # Red (paused/stopped)
        self.text_gray = "#666666"        # Gray text
        self.text_white = "#cccccc"       # Off-white
        
        self.root.configure(bg=self.bg_dark)
        
        # Flag to prevent multiple close attempts
        self.is_closing = False
        
        # Timer variables
        self.total_seconds = 3600  # Default 1 hour
        self.remaining_seconds = self.total_seconds
        self.is_running = False
        self.timer_thread = None
        self.start_time = None
        self.end_time = None
        
        # Time options in minutes
        self.time_options = {
            "15 Minutes": 900,
            "30 Minutes": 1800,
            "45 Minutes": 2700,
            "1 Hour": 3600,
            "1.5 Hours": 5400,
            "2 Hours": 7200,
            "3 Hours": 10800,
            "4 Hours": 14400,
            "5 Hours": 18000,
        }
        
        # Override close button
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # Bind ESC key to closing
        self.root.bind("<Escape>", lambda e: self.on_closing())
        
        self.setup_gui()
        
    def setup_gui(self):
        """Setup the modern GUI elements"""
        # Main container
        main_frame = tk.Frame(self.root, bg=self.bg_dark)
        main_frame.pack(expand=True, fill="both", padx=20, pady=20)
        
        # Header section
        header_frame = tk.Frame(main_frame, bg=self.bg_dark)
        header_frame.pack(pady=(0, 15), fill="x")
        
        # Title
        title_label = tk.Label(
            header_frame,
            text="⚡ OSCP PREPARATION TIMER",
            font=("Segoe UI", 16, "bold"),
            bg=self.bg_dark,
            fg=self.text_white
        )
        title_label.pack(side="left", padx=(0, 30))
        
        # Time selector
        selector_frame = tk.Frame(header_frame, bg=self.bg_dark)
        selector_frame.pack(side="left")
        
        select_label = tk.Label(
            selector_frame,
            text="DURATION",
            font=("Consolas", 8, "bold"),
            bg=self.bg_dark,
            fg=self.text_gray
        )
        select_label.pack()
        
        # Style for combobox
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Modern.TCombobox',
                       fieldbackground=self.bg_medium,
                       background=self.accent_border,
                       foreground=self.text_white,
                       arrowcolor=self.text_gray,
                       bordercolor=self.accent_border,
                       lightcolor=self.accent_border,
                       darkcolor=self.accent_border)
        
        self.time_var = tk.StringVar(value="1 Hour")
        self.time_dropdown = ttk.Combobox(
            selector_frame,
            textvariable=self.time_var,
            values=list(self.time_options.keys()),
            state="readonly",
            width=12,
            font=("Consolas", 9),
            style='Modern.TCombobox'
        )
        self.time_dropdown.pack()
        self.time_dropdown.bind("<<ComboboxSelected>>", self.on_time_selected)
        
        # Digital clock display frame
        timer_frame = tk.Frame(
            main_frame,
            bg=self.bg_medium,
            highlightbackground=self.accent_border,
            highlightthickness=2,
            relief="flat"
        )
        timer_frame.pack(pady=15, fill="both", expand=True)
        
        # Timer display container - centered
        timer_container = tk.Frame(timer_frame, bg=self.bg_medium)
        timer_container.place(relx=0.5, rely=0.5, anchor="center")
        
        # Digital clock style - monospace font
        fallback_font = ("Consolas", 58, "bold")
        
        # Hours with digital styling
        self.hours_label = tk.Label(
            timer_container,
            text="0",
            font=fallback_font,
            bg=self.bg_medium,
            fg=self.text_green,
            width=2
        )
        self.hours_label.grid(row=0, column=0, padx=2)
        
        # Colon - no animation
        tk.Label(
            timer_container,
            text=":",
            font=fallback_font,
            bg=self.bg_medium,
            fg=self.text_gray
        ).grid(row=0, column=1)
        
        # Minutes
        self.minutes_label = tk.Label(
            timer_container,
            text="60",
            font=fallback_font,
            bg=self.bg_medium,
            fg=self.text_green,
            width=2
        )
        self.minutes_label.grid(row=0, column=2, padx=2)
        
        # Colon - no animation
        tk.Label(
            timer_container,
            text=":",
            font=fallback_font,
            bg=self.bg_medium,
            fg=self.text_gray
        ).grid(row=0, column=3)
        
        # Seconds
        self.seconds_label = tk.Label(
            timer_container,
            text="00",
            font=fallback_font,
            bg=self.bg_medium,
            fg=self.text_green,
            width=2
        )
        self.seconds_label.grid(row=0, column=4, padx=2)
        
        # Status indicator
        self.status_label = tk.Label(
            timer_frame,
            text="● READY",
            font=("Consolas", 9, "bold"),
            bg=self.bg_medium,
            fg=self.text_gray
        )
        self.status_label.pack(side="bottom", pady=10)
        
        # Control buttons with subtle design
        button_frame = tk.Frame(main_frame, bg=self.bg_dark)
        button_frame.pack(pady=15)
        
        # Start button
        self.start_button = tk.Button(
            button_frame,
            text="▶ START",
            command=self.start_timer,
            font=("Segoe UI", 10, "bold"),
            bg="#1a4d1a",
            fg=self.text_white,
            activebackground="#2a5d2a",
            activeforeground=self.text_white,
            width=14,
            height=2,
            relief="flat",
            cursor="hand2",
            borderwidth=0
        )
        self.start_button.pack(side="left", padx=8)
        
        # Reset button
        self.reset_button = tk.Button(
            button_frame,
            text="↻ RESET",
            command=self.reset_timer,
            font=("Segoe UI", 10, "bold"),
            bg="#4d1a1a",
            fg=self.text_white,
            activebackground="#5d2a2a",
            activeforeground=self.text_white,
            width=14,
            height=2,
            relief="flat",
            cursor="hand2",
            borderwidth=0
        )
        self.reset_button.pack(side="left", padx=8)
        
        # Initialize display
        self.update_display()
    
    def on_time_selected(self, event=None):
        """Handle time selection from dropdown"""
        if not self.is_running:
            selected_time = self.time_var.get()
            self.total_seconds = self.time_options[selected_time]
            self.remaining_seconds = self.total_seconds
            self.update_display()
    
    def update_display(self):
        """Update the timer display"""
        hours = self.remaining_seconds // 3600
        minutes = (self.remaining_seconds % 3600) // 60
        seconds = self.remaining_seconds % 60
        
        self.hours_label.config(text=f"{hours:01d}")
        self.minutes_label.config(text=f"{minutes:02d}")
        self.seconds_label.config(text=f"{seconds:02d}")
        
        # Change color based on running state
        if self.is_running:
            color = self.text_green
        else:
            color = self.text_red if self.remaining_seconds < self.total_seconds else self.text_green
        
        self.hours_label.config(fg=color)
        self.minutes_label.config(fg=color)
        self.seconds_label.config(fg=color)
    
    def start_timer(self):
        """Start or pause the timer"""
        if not self.is_running:
            self.is_running = True
            self.start_time = datetime.now()
            self.start_button.config(text="⏸ PAUSE", bg="#4d4d1a")
            self.status_label.config(text="● RUNNING", fg=self.text_green)
            self.time_dropdown.config(state="disabled")
            self.reset_button.config(state="disabled")
            
            # Start timer thread
            self.timer_thread = threading.Thread(target=self.run_timer, daemon=True)
            self.timer_thread.start()
        else:
            self.is_running = False
            self.start_button.config(text="▶ RESUME", bg="#1a4d1a")
            self.status_label.config(text="● PAUSED", fg=self.text_red)
            self.reset_button.config(state="normal")
    
    def run_timer(self):
        """Run the countdown timer"""
        while self.is_running and self.remaining_seconds > 0:
            time.sleep(1)
            if self.is_running:
                self.remaining_seconds -= 1
                self.root.after(0, self.update_display)
        
        if self.remaining_seconds <= 0 and self.is_running:
            self.is_running = False
            self.end_time = datetime.now()
            self.root.after(0, self.timer_completed)
    
    def timer_completed(self):
        """Handle timer completion"""
        self.start_button.config(text="▶ START", bg="#1a4d1a")
        self.status_label.config(text="● COMPLETE", fg=self.text_green)
        self.time_dropdown.config(state="readonly")
        self.reset_button.config(state="normal")
        messagebox.showinfo("Timer Complete", "⏰ Time's up! Great work on your OSCP preparation!")
        self.show_log_dialog()
    
    def reset_timer(self):
        """Reset the timer to selected time"""
        self.is_running = False
        self.remaining_seconds = self.total_seconds
        self.update_display()
        self.start_button.config(text="▶ START", bg="#1a4d1a")
        self.status_label.config(text="● READY", fg=self.text_gray)
        self.time_dropdown.config(state="readonly")
        self.reset_button.config(state="normal")
    
    def on_closing(self):
        """Handle window closing event"""
        if self.is_closing:
            return
        
        if self.is_running:
            self.is_running = False
        
        # If timer was started, ask for log
        if self.start_time is not None:
            self.end_time = datetime.now()
            self.is_closing = True
            self.show_log_dialog()
        else:
            self.root.destroy()
    
    def show_log_dialog(self):
        """Show modern dialog to collect activity log"""
        # Create a modal dialog
        log_window = tk.Toplevel(self.root)
        log_window.title("Session Log")
        log_window.geometry("600x450")
        log_window.minsize(500, 400)
        log_window.configure(bg=self.bg_dark)
        log_window.transient(self.root)
        log_window.grab_set()
        
        # Prevent closing without input
        log_window.protocol("WM_DELETE_WINDOW", lambda: None)
        
        # Main container
        container = tk.Frame(log_window, bg=self.bg_dark)
        container.pack(expand=True, fill="both", padx=30, pady=30)
        
        # Header with icon
        header_label = tk.Label(
            container,
            text="📝 What did you accomplish?",
            font=("Segoe UI", 16, "bold"),
            bg=self.bg_dark,
            fg=self.text_white
        )
        header_label.pack(pady=(0, 10))
        
        # Time info card
        if self.start_time and self.end_time:
            duration = self.end_time - self.start_time
            hours, remainder = divmod(duration.total_seconds(), 3600)
            minutes, seconds = divmod(remainder, 60)
            
            time_info = f"From: {self.start_time.strftime('%I:%M:%S %p')}  →  To: {self.end_time.strftime('%I:%M:%S %p')}  •  Duration: {int(hours)}h {int(minutes)}m {int(seconds)}s"
        else:
            time_info = "Session details"
        
        time_frame = tk.Frame(container, bg=self.bg_medium, highlightbackground=self.accent_border, highlightthickness=1)
        time_frame.pack(pady=(0, 20), fill="x")
        
        time_label = tk.Label(
            time_frame,
            text=time_info,
            font=("Consolas", 9),
            bg=self.bg_medium,
            fg=self.text_white,
            pady=12
        )
        time_label.pack()
        
        # Instruction
        instruction_label = tk.Label(
            container,
            text="Describe your activities, achievements, and learnings:",
            font=("Segoe UI", 10),
            bg=self.bg_dark,
            fg=self.text_gray
        )
        instruction_label.pack(anchor="w", pady=(0, 8))
        
        # Text input with modern styling
        text_frame = tk.Frame(container, bg=self.bg_dark)
        text_frame.pack(fill="both", expand=True)
        
        text_widget = tk.Text(
            text_frame,
            font=("Consolas", 10),
            wrap="word",
            bg=self.bg_medium,
            fg=self.text_white,
            insertbackground=self.text_green,
            selectbackground=self.accent_border,
            selectforeground=self.text_white,
            relief="flat",
            borderwidth=0,
            padx=10,
            pady=10
        )
        text_widget.pack(fill="both", expand=True)
        text_widget.focus_set()
        
        # Scrollbar
        scrollbar = tk.Scrollbar(text_widget, command=text_widget.yview)
        scrollbar.pack(side="right", fill="y")
        text_widget.config(yscrollcommand=scrollbar.set)
        
        # Button frame
        button_frame = tk.Frame(container, bg=self.bg_dark)
        button_frame.pack(pady=(20, 0))
        
        def save_and_close():
            activity_text = text_widget.get("1.0", "end-1c").strip()
            
            # Close the log window first
            log_window.destroy()
            
            # Only log if there's actual text
            if activity_text:
                self.save_log_to_excel(activity_text)
            
            # Then close the main window
            self.root.destroy()
        
        # Save button with modern styling
        save_button = tk.Button(
            button_frame,
            text="💾 SAVE & CLOSE",
            command=save_and_close,
            font=("Segoe UI", 11, "bold"),
            bg="#1a4d1a",
            fg=self.text_white,
            activebackground="#2a5d2a",
            activeforeground=self.text_white,
            width=20,
            height=2,
            cursor="hand2",
            relief="flat",
            borderwidth=0
        )
        save_button.pack()
        
        # Hint text
        hint_label = tk.Label(
            container,
            text="Press Ctrl+Enter to save  •  Leave blank to skip logging",
            font=("Consolas", 8),
            bg=self.bg_dark,
            fg=self.text_gray
        )
        hint_label.pack(pady=(10, 0))
        
        # Bind Enter key (Ctrl+Enter) to save
        log_window.bind("<Control-Return>", lambda e: save_and_close())
    
    def save_log_to_excel(self, activity_text):
        """Save the activity log to Excel spreadsheet"""
        try:
            excel_file = "OSCP_Learning_Log.xlsx"
            
            # Check if file exists
            if os.path.exists(excel_file):
                workbook = load_workbook(excel_file)
                sheet = workbook.active
            else:
                # Create new workbook with headers
                workbook = Workbook()
                sheet = workbook.active
                sheet.title = "OSCP Study Log"
                
                # Define header style
                header_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
                header_fill = PatternFill(start_color='1F4788', end_color='1F4788', fill_type='solid')
                header_alignment = Alignment(horizontal='center', vertical='center')
                
                # Create headers - Updated with From, To, Duration
                headers = ['Date', 'Day', 'From', 'To', 'Duration', 'Activities & Learnings']
                for col, header in enumerate(headers, start=1):
                    cell = sheet.cell(row=1, column=col)
                    cell.value = header
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = header_alignment
                
                # Set column widths
                sheet.column_dimensions['A'].width = 12  # Date
                sheet.column_dimensions['B'].width = 12  # Day
                sheet.column_dimensions['C'].width = 14  # From
                sheet.column_dimensions['D'].width = 14  # To
                sheet.column_dimensions['E'].width = 14  # Duration
                sheet.column_dimensions['F'].width = 60  # Activities
                
                # Freeze header row
                sheet.freeze_panes = 'A2'
            
            # Calculate duration
            duration = self.end_time - self.start_time if self.start_time and self.end_time else timedelta(0)
            hours, remainder = divmod(duration.total_seconds(), 3600)
            minutes, seconds = divmod(remainder, 60)
            duration_str = f"{int(hours)}h {int(minutes)}m {int(seconds)}s"
            
            # Prepare data
            date_str = self.start_time.strftime("%Y-%m-%d") if self.start_time else datetime.now().strftime("%Y-%m-%d")
            day_str = self.start_time.strftime("%A") if self.start_time else datetime.now().strftime("%A")
            from_time_str = self.start_time.strftime("%I:%M:%S %p") if self.start_time else ""
            to_time_str = self.end_time.strftime("%I:%M:%S %p") if self.end_time else ""
            
            # Find next empty row
            next_row = sheet.max_row + 1
            
            # Define cell styles
            cell_font = Font(name='Calibri', size=11)
            cell_alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            cell_border = Border(
                left=Side(style='thin', color='CCCCCC'),
                right=Side(style='thin', color='CCCCCC'),
                top=Side(style='thin', color='CCCCCC'),
                bottom=Side(style='thin', color='CCCCCC')
            )
            
            # Alternate row colors for better readability
            if next_row % 2 == 0:
                cell_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
            else:
                cell_fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
            
            # Add data to cells - Updated with From, To, Duration
            data = [date_str, day_str, from_time_str, to_time_str, duration_str, activity_text]
            for col, value in enumerate(data, start=1):
                cell = sheet.cell(row=next_row, column=col)
                cell.value = value
                cell.font = cell_font
                cell.alignment = cell_alignment
                cell.border = cell_border
                cell.fill = cell_fill
            
            # Save workbook
            workbook.save(excel_file)
            
            print(f"✓ Log saved successfully to {excel_file}")
            messagebox.showinfo("Success", f"✓ Session logged successfully!\n\nSaved to: {excel_file}")
            
        except Exception as e:
            print(f"Error saving to Excel: {str(e)}")
            messagebox.showerror("Error", f"Failed to save log:\n{str(e)}")


def main():
    root = tk.Tk()
    app = OSCPTimer(root)
    root.mainloop()


if __name__ == "__main__":
    main()
