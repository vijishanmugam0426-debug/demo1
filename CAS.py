print("**** ADVANCED CROWD ALERTING SYSTEM ****")

import time as t
import tkinter as tk
from tkinter import messagebox, ttk
import qrcode
from PIL import Image, ImageTk
import pygame as p
import os
import webbrowser
from datetime import datetime
import openpyxl
from openpyxl import Workbook
import json

# Initialize pygame mixer for sound
p.init()
p.mixer.init()

# System Configuration
locations = ["new bus stand", "old bus stand", "seelanayankenpatti", "mallur", "kandhampatti byepass"]
members = {
    "new bus stand": ["viji", "subi", "prem"],
    "old bus stand": ["jagath", "shanmugam", "malar", "prem"],
    "seelanayankenpatti": ["velu", "sharvesh", "yazhni"],
    "mallur": ["Vijay", "deepak", "balaji"],
    "kandhampatti": ["naji", "pavi", "narmatha"]
}

location_limit = {
    "new bus stand": 70,
    "old bus stand": 90,
    "seelanayankenpatti": 100,
    "mallur": 80,
    "kandhampatti": 150,
}

emergency_contacts = {
    "ambulance": "+91102",
    "fire_service": "+91103", 
    "food_department": "+91105",
    "water_department": "+91106",
    "electricity board": "+91107",
}

class CrowdSystem:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Crowd Alerting System")
        self.root.geometry("900x700")

        
        self.current_location = ""
        self.current_crowd = 0
        self.people_data = []
        self.crowd_data = []
        self.qr_scanner_window = None
        self.is_alarm_playing = False
        self.alarm_sound = None
        
        self.create_gui()
        self.load_existing_data()

    def set_background(self):
        try:
            image_obj = Image.open("C:\\Users\\Admin\\Pictures\\crowd.jpg")
            image_obj = image_obj.resize((100, 100), Image.Resampling.LANCZOS)
            self.bg_image = ImageTk.PhotoImage(image_obj)
        except FileNotFoundError:
            print("Background image file not found. Using default background.")
            self.root.configure(bg='#2c3e50')
            return
        except Exception as e:
            print(f"Error loading background image: {e}")
            self.root.configure(bg='#2c3e50')
            return

        # Create background label that covers entire window
        bg_label = tk.Label(self.root, image=self.bg_image)
        bg_label.place(x=0, y=0, relwidth=100, relheight=100)

        # Set root background to empty so image shows through
        self.root.configure(bg='')

    def create_gui(self):
        # Main Frame - Make it transparent or semi-transparent
        main_frame = tk.Frame(self.root, bg='white', relief='raised', bd=2)
        main_frame.place(relx=0.5, rely=0.5, anchor='center', width=800, height=800)

        title = tk.Label(main_frame, text="🚨 CROWD ALERTING SYSTEM",
                         font=("Arial", 18, "bold"), bg='#2c3e50', fg='white')
        title.pack(fill='x', pady=10)

        # Notebook for Tabs
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Monitoring Tab
        monitor_tab = ttk.Frame(notebook)
        notebook.add(monitor_tab, text="📊 Monitoring")
        self.setup_monitoring_tab(monitor_tab)
        
        # QR Code Tab
        qr_tab = ttk.Frame(notebook)
        notebook.add(qr_tab, text="📱 QR System")
        self.setup_qr_tab(qr_tab)
        
        # People Registration Tab
        people_tab = ttk.Frame(notebook)
        notebook.add(people_tab, text="👥 People Data")
        self.setup_people_tab(people_tab)
        
        # Emergency Tab
        emergency_tab = ttk.Frame(notebook)
        notebook.add(emergency_tab, text="🚨 Emergency")
        self.setup_emergency_tab(emergency_tab)
        
        # Export Tab
        export_tab = ttk.Frame(notebook)
        notebook.add(export_tab, text="💾 Export Data")
        self.setup_export_tab(export_tab)
    
    def setup_monitoring_tab(self, tab):
        # Location Selection
        loc_frame = tk.LabelFrame(tab, text="📍 Select Location", font=("Arial", 11, "bold"), bg='white')
        loc_frame.pack(fill='x', padx=10, pady=5)
        
        self.loc_var = tk.StringVar()
        loc_combo = ttk.Combobox(loc_frame, textvariable=self.loc_var, values=locations, state="readonly", font=("Arial", 10))
        loc_combo.pack(padx=10, pady=10)
        loc_combo.bind('<<ComboboxSelected>>', self.set_location)
        
        # Crowd Input
        crowd_frame = tk.LabelFrame(tab, text="👥 Crowd Management", font=("Arial", 11, "bold"), bg='white')
        crowd_frame.pack(fill='x', padx=10, pady=5)
        
        tk.Label(crowd_frame, text="Current Crowd Count:", font=("Arial", 10), bg='white').pack(pady=5)
        self.crowd_var = tk.StringVar(value="0")
        crowd_entry = tk.Entry(crowd_frame, textvariable=self.crowd_var, font=("Arial", 12), width=10, justify='center')
        crowd_entry.pack(pady=5)
        
        # Monitor Button
        tk.Button(tab, text="🚀 START LIVE MONITORING", command=self.start_monitoring,
                 bg="#27ae60", fg="white", font=("Arial", 12, "bold"), width=25, height=2).pack(pady=10)
        
        # Status Display
        self.status_label = tk.Label(tab, text="Status: Ready", font=("Arial", 12, "bold"), 
                                   bg="gray", fg="white", width=30, height=2, relief='solid')
        self.status_label.pack(pady=10)
        
        # Live Info Display
        info_frame = tk.LabelFrame(tab, text="📈 Live Information Dashboard", font=("Arial", 11, "bold"), bg='white')
        info_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        self.info_text = tk.Text(info_frame, height=10, width=80, font=("Consolas", 9))
        scrollbar = tk.Scrollbar(info_frame, command=self.info_text.yview)
        self.info_text.config(yscrollcommand=scrollbar.set)
        
        self.info_text.pack(side='left', fill='both', expand=True, padx=5, pady=5)
        scrollbar.pack(side='right', fill='y', padx=5, pady=5)
        
        self.info_text.insert('1.0', "System Ready...\nSelect location and start monitoring.")
        self.info_text.config(state='disabled')
    
    def setup_qr_tab(self, tab):
        # QR Code Generation
        qr_frame = tk.LabelFrame(tab, text="📱 QR Code System", font=("Arial", 11, "bold"), bg='white')
        qr_frame.pack(fill='x', padx=10, pady=5)
        
        # QR Display Frame
        qr_display_frame = tk.Frame(qr_frame, bg='white')
        qr_display_frame.pack(pady=10, fill='x')
        
        # Left side - QR Code
        left_frame = tk.Frame(qr_display_frame, bg='white')
        left_frame.pack(side='left', padx=10)
        
        # Try to load existing QR image first
        try:
            # Load the existing QR image
            qr_img = Image.open(r"C:\Users\Admin\Documents\qr.png")
            qr_img = qr_img.resize((220, 220), Image.Resampling.LANCZOS)
            self.qr_photo = ImageTk.PhotoImage(qr_img)

            self.qr_label = tk.Label(left_frame, image=self.qr_photo,
                                   text="", font=("Arial", 10), bg='white',
                                   width=220, height=220, relief='solid')
            self.qr_label.pack(pady=10)

        except FileNotFoundError:
            # If QR image doesn't exist, show placeholder
            self.qr_label = tk.Label(left_frame,
                text="QR Code Image\nNot Found!\n\nClick 'Generate QR Code'\nto create new QR",
                font=("Arial", 10), bg='white', width=30, height=12, relief='solid')
            self.qr_label.pack(pady=10)
        except Exception as e:
            print(f"Error loading QR image: {e}")
            self.qr_label = tk.Label(left_frame,
                text="Error loading QR image",
                font=("Arial", 10), bg='white', width=30, height=12, relief='solid')
            self.qr_label.pack(pady=10)

        # Right side - Instructions and controls
        right_frame = tk.Frame(qr_display_frame, bg='white')
        right_frame.pack(side='right', padx=10, fill='both', expand=True)
        
        # QR Buttons
        tk.Button(right_frame, text="🔄 Generate QR Code", command=self.generate_data_entry_qr,
                 bg="#3498db", fg="white", font=("Arial", 10, "bold"), width=20).pack(pady=5)
        
        tk.Button(right_frame, text="📱 Open Data Entry Form", command=self.open_qr_scanner,
                 bg="#9b59b6", fg="white", font=("Arial", 10), width=20).pack(pady=5)
        
        tk.Button(right_frame, text="🖼️ Load QR Image", command=self.load_qr_image,
                 bg="#e67e22", fg="white", font=("Arial", 10), width=20).pack(pady=5)
        
        tk.Button(right_frame, text="📊 Show QR Stats", command=self.show_qr_stats,
                 bg="#2c3e50", fg="white", font=("Arial", 10), width=20).pack(pady=5)
        
        # Quick Action Buttons
        quick_frame = tk.Frame(right_frame, bg='white')
        quick_frame.pack(pady=10)
        
        tk.Button(quick_frame, text="👤 Quick Register", command=self.quick_register,
                 bg="#08A11F", fg="white", font=("Arial", 9), width=15).pack(side='left', padx=5)
        
        tk.Button(quick_frame, text="👥 Register Family", command=self.register_family,
                 bg="#2708a0", fg="white", font=("Arial", 9), width=15).pack(side='left', padx=5)
        
        # QR Instructions
        instr_frame = tk.LabelFrame(tab, text="📋 QR Code Instructions", font=("Arial", 11, "bold"), bg='white')
        instr_frame.pack(fill='x', padx=10, pady=5)
        
        instructions = """1. Select location and click 'Generate QR Code'
2. People scan QR with phone camera/QR app  
3. Scanning shows instructions to open data entry form
4. Click 'Open Data Entry Form' to manually open form
5. Data automatically saved to system
6. Crowd count increases automatically"""

        tk.Label(instr_frame, text=instructions, font=("Arial", 9), 
                justify='left', bg='white').pack(padx=10, pady=10)
    
    def setup_people_tab(self, tab):
        # Manual Registration
        reg_frame = tk.LabelFrame(tab, text="👤 Manual Registration", font=("Arial", 11, "bold"), bg='white')
        reg_frame.pack(fill='x', padx=10, pady=5)
        
        fields_frame = tk.Frame(reg_frame, bg='white')
        fields_frame.pack(padx=10, pady=10)
        
        tk.Label(fields_frame, text="Full Name:", font=("Arial", 9), bg='white').grid(row=0, column=0, padx=5, pady=5, sticky='e')
        self.name_var = tk.StringVar()
        tk.Entry(fields_frame, textvariable=self.name_var, width=20, font=("Arial", 9)).grid(row=0, column=1, padx=5, pady=5)
        
        tk.Label(fields_frame, text="Age:", font=("Arial", 9), bg='white').grid(row=0, column=2, padx=5, pady=5, sticky='e')
        self.age_var = tk.StringVar()
        tk.Entry(fields_frame, textvariable=self.age_var, width=10, font=("Arial", 9)).grid(row=0, column=3, padx=5, pady=5)
        
        tk.Label(fields_frame, text="Gender:", font=("Arial", 9), bg='white').grid(row=0, column=4, padx=5, pady=5, sticky='e')
        self.gender_var = tk.StringVar()
        gender_combo = ttk.Combobox(fields_frame, textvariable=self.gender_var, 
                                   values=["Male", "Female", "Other"], width=10, state="readonly", font=("Arial", 9))
        gender_combo.grid(row=0, column=5, padx=5, pady=5)
        
        tk.Label(fields_frame, text="Phone:", font=("Arial", 9), bg='white').grid(row=1, column=0, padx=5, pady=5, sticky='e')
        self.phone_var = tk.StringVar()
        tk.Entry(fields_frame, textvariable=self.phone_var, width=20, font=("Arial", 9)).grid(row=1, column=1, padx=5, pady=5)
        
        tk.Label(fields_frame, text="Address:", font=("Arial", 9), bg='white').grid(row=1, column=2, padx=5, pady=5, sticky='e')
        self.address_var = tk.StringVar()
        tk.Entry(fields_frame, textvariable=self.address_var, width=20, font=("Arial", 9)).grid(row=1, column=3, padx=5, pady=5)
        
        tk.Button(fields_frame, text="➕ Add Person", command=self.add_person,
                 bg="#e74c3c", fg="white", font=("Arial", 10, "bold")).grid(row=1, column=5, padx=10, pady=5)
        
        # People List
        list_frame = tk.LabelFrame(tab, text="📋 Registered People", font=("Arial", 11, "bold"), bg='white')
        list_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        columns = ("ID", "Name", "Age", "Gender", "Phone", "Location", "Entry Time")
        self.people_tree = ttk.Treeview(list_frame, columns=columns, show='headings', height=12)
        
        # Configure columns
        column_widths = [80, 120, 60, 80, 100, 120, 150]
        for col, width in zip(columns, column_widths):
            self.people_tree.heading(col, text=col)
            self.people_tree.column(col, width=width)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.people_tree.yview)
        self.people_tree.configure(yscrollcommand=scrollbar.set)
        
        self.people_tree.pack(side='left', fill='both', expand=True, padx=5, pady=5)
        scrollbar.pack(side='right', fill='y', padx=5, pady=5)
    
    def setup_emergency_tab(self, tab):
        # Emergency Contacts
        contacts_frame = tk.LabelFrame(tab, text="Emergency Contacts", font=("Arial", 11, "bold"), bg='white')
        contacts_frame.pack(fill='x', padx=10, pady=5)
        
        contacts_text = ""
        for service, number in emergency_contacts.items():
            contacts_text += f"• {service.replace('_', ' ').title()}: {number}\n"
        
        tk.Label(contacts_frame, text=contacts_text, font=("Arial", 10), 
                justify='left', bg='white').pack(padx=10, pady=10)
        
        # Emergency Actions
        action_frame = tk.LabelFrame(tab, text="Emergency Actions", font=("Arial", 11, "bold"), bg='white')
        action_frame.pack(fill='x', padx=10, pady=5)
        
        # Alarm control buttons
        alarm_btn_frame = tk.Frame(action_frame, bg='white')
        alarm_btn_frame.pack(pady=10)
        
        tk.Button(alarm_btn_frame, text="🔊 TEST ALARM SOUND", command=self.test_alarm_sound,
                 bg="#e74c3c", fg="white", font=("Arial", 12, "bold"), width=20, height=2).pack(pady=5)
        
        tk.Button(alarm_btn_frame, text="⏹️ STOP ALARM", command=self.stop_alarm_sound,
                 bg="#2c3e50", fg="white", font=("Arial", 12, "bold"), width=20, height=2).pack(pady=5)
        

    def setup_export_tab(self, tab):
        # Export Options
        export_frame = tk.LabelFrame(tab, text=" Export Data", font=("Arial", 11, "bold"), bg='white')
        export_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Excel Export Buttons
        excel_frame = tk.LabelFrame(export_frame, text="Export to Excel", font=("Arial", 10, "bold"), bg='white')
        excel_frame.pack(fill='x', padx=10, pady=5)
        
        tk.Button(excel_frame, text=" Export People Data to Excel", command=self.export_people_excel,
                 bg="#27ae60", fg="white", font=("Arial", 10, "bold"), width=25).pack(pady=5)
        
        tk.Button(excel_frame, text="Export Crowd Data to Excel", command=self.export_crowd_excel,
                 bg="#3498db", fg="white", font=("Arial", 10, "bold"), width=25).pack(pady=5)
        
        tk.Button(excel_frame, text="Export Complete Report", command=self.export_complete_report,
                 bg="#9b59b6", fg="white", font=("Arial", 10, "bold"), width=25).pack(pady=5)

        # Auto-save Toggle
        auto_frame = tk.LabelFrame(export_frame, text="Auto-Save Settings", font=("Arial", 10, "bold"), bg='white')
        auto_frame.pack(fill='x', padx=10, pady=5)

        self.auto_save_var = tk.BooleanVar(value=True)
        tk.Checkbutton(auto_frame, text="Automatically save data to Excel", variable=self.auto_save_var,
                      font=("Arial", 9), bg='white').pack(pady=5)
        
        # Statistics Display
        stats_frame = tk.LabelFrame(export_frame, text= "System Statistics", font=("Arial", 11, "bold"),bg='white')
        stats_frame.pack(fill='x', padx=10, pady=5)
        
        self.stats_text = tk.Text(stats_frame, height=6, width=80, font=("Consolas", 9))
        self.stats_text.pack(padx=10, pady=10, fill='both', expand=True)
        self.update_statistics()
    
    def load_qr_image(self):
        """Load and display the existing QR image file"""
        try:
            # Load the existing QR image
            qr_img = Image.open(r"C:\Users\Admin\Documents\qr.png")
            qr_img = qr_img.resize((220, 220), Image.Resampling.LANCZOS)
            self.qr_photo = ImageTk.PhotoImage(qr_img)
            
            self.qr_label.config(image=self.qr_photo, text="")
            
            messagebox.showinfo("QR Image Loaded", 
                "✅ QR Code image loaded successfully!\n\n"
                "This QR code can be scanned by people to get instructions for data entry.")
                
        except FileNotFoundError:
            messagebox.showerror("File Not Found", 
                "❌ QR image file not found!\n\n"
                "File path: C:\\Users\\Admin\\Documents\\qr.png\n\n"
                "Please generate a new QR code first.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load QR image: {str(e)}")

    def set_location(self, event):
        self.current_location = self.loc_var.get()
        messagebox.showinfo("Location Set", f" Location fixed: {self.current_location}")
        self.update_statistics()
    
    def generate_data_entry_qr(self):
        """Generate QR code that contains instructions to open data entry form"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        # Create QR data with clear instructions
        qr_data = f"""CROWD MANAGEMENT SYSTEM
📍 Location: {self.current_location}
👥 Current Crowd: {self.crowd_var.get()}
🚧 Max Capacity: {location_limit.get(self.current_location, 'N/A')}

📱 INSTRUCTIONS:
1. Scan this QR code
2. Note down the location: {self.current_location}
3. Go to the registration desk
4. Ask staff to open data entry form
5. Fill your details in the form

📍 Location to tell staff: {self.current_location}

For quick registration, show this message to staff."""

        try:
            qr = qrcode.QRCode(
                version=2,
                error_correction=qrcode.constants.ERROR_CORRECT_L,
                box_size=8,
                border=4,
            )
            qr.add_data(qr_data)
            qr.make(fit=True)
            
            # Create QR code image
            qr_img = qr.make_image(fill_color="blue", back_color="white")
            
            # Save to both locations
            self.qr_img_path = "data_entry_qr.png"
            qr_img.save(self.qr_img_path)
            qr_img.save(r"C:\Users\Admin\Documents\qr.png")
            
            # Display QR code
            img = Image.open(self.qr_img_path)
            img = img.resize((220, 220), Image.Resampling.LANCZOS)
            img_tk = ImageTk.PhotoImage(img)
            
            self.qr_label.config(image=img_tk, text="")
            self.qr_label.image = img_tk
            
            messagebox.showinfo("QR Generated", 
                "✅ QR Code Created Successfully!\n\n"
                "When people scan this QR code, they will see:\n"
                "• Location information\n"
                "• Instructions to register\n"
                "• What to tell staff\n\n"
                "Staff can then click 'Open Data Entry Form' to register them.")
                
        except Exception as e:
            messagebox.showerror("QR Error", f"Failed to generate QR: {str(e)}")
    
    def open_qr_scanner(self):
        """Open the data entry form directly"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        if self.qr_scanner_window and self.qr_scanner_window.winfo_exists():
            self.qr_scanner_window.lift()
            return
        
        # Create data entry form window
        self.qr_scanner_window = tk.Toplevel(self.root)
        self.qr_scanner_window.title("📱 Data Entry Form - QR Registration")
        self.qr_scanner_window.geometry("400x500")
        self.qr_scanner_window.configure(bg='#ecf0f1')
        
        # Header
        header = tk.Label(self.qr_scanner_window, text="📱 DATA ENTRY FORM", 
                         font=("Arial", 16, "bold"), bg='#3498db', fg='white')
        header.pack(fill='x', pady=10)
        
        # Location Info
        loc_info = tk.Label(self.qr_scanner_window, 
                           text=f"📍 Location: {self.current_location}\n👥 Current Crowd: {self.crowd_var.get()}",
                           font=("Arial", 12, "bold"), bg='#ecf0f1', fg='#2c3e50')
        loc_info.pack(pady=5)
        
        # Form Frame
        form_frame = tk.Frame(self.qr_scanner_window, bg='#ecf0f1')
        form_frame.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Form Fields
        fields = [
            ("Full Name:", "name"),
            ("Age:", "age"), 
            ("Gender:", "gender"),
            ("Phone Number:", "phone"),
            ("Address:", "address")
        ]
        
        self.scan_vars = {}
        row = 0
        
        for label_text, field_name in fields:
            tk.Label(form_frame, text=label_text, font=("Arial", 10), bg='#ecf0f1').grid(row=row, column=0, sticky='w', pady=8)
            
            if field_name == "gender":
                var = tk.StringVar()
                combo = ttk.Combobox(form_frame, textvariable=var, values=["Male", "Female", "Other"], state="readonly", width=25)
                combo.grid(row=row, column=1, pady=8, padx=5)
                self.scan_vars[field_name] = var
            else:
                var = tk.StringVar()
                entry = tk.Entry(form_frame, textvariable=var, width=27, font=("Arial", 10))
                entry.grid(row=row, column=1, pady=8, padx=5)
                self.scan_vars[field_name] = var
            
            row += 1
        
        # Submit Button
        tk.Button(form_frame, text="✅ SUBMIT REGISTRATION", command=self.submit_qr_data,
                 bg="#27ae60", fg="white", font=("Arial", 12, "bold"), width=25, height=2).grid(row=row, column=0, columnspan=2, pady=20)
    
    def quick_register(self):
        """Quick registration for one person"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        # Simple quick registration form
        quick_window = tk.Toplevel(self.root)
        quick_window.title("Quick Registration")
        quick_window.geometry("300x300")
        quick_window.configure(bg='#ecf0f1')
        
        tk.Label(quick_window, text="Quick Registration", font=("Arial", 14, "bold"), bg='#ecf0f1').pack(pady=10)
        tk.Label(quick_window, text=f"Location: {self.current_location}", font=("Arial", 10), bg='#ecf0f1').pack()
        
        name_var = tk.StringVar()
        age_var = tk.StringVar()
        
        tk.Label(quick_window, text="Name:", bg='#ecf0f1').pack(pady=5)
        tk.Entry(quick_window, textvariable=name_var, width=20).pack(pady=5)
        
        tk.Label(quick_window, text="Age:", bg='#ecf0f1').pack(pady=5)
        tk.Entry(quick_window, textvariable=age_var, width=10).pack(pady=5)
        
        def submit_quick():
            name = name_var.get().strip()
            age = age_var.get().strip()
            
            if name and age and age.isdigit():
                # Add to people data
                person_id = f"P{len(self.people_data)+1:04d}"
                entry_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                person_data = {
                    "id": person_id,
                    "name": name,
                    "age": age,
                    "gender": "Not Specified",
                    "phone": "",
                    "address": "",
                    "location": self.current_location,
                    "entry_time": entry_time,
                    "source": "Quick"
                }
                self.people_data.append(person_data)
                
                # Update treeview
                self.people_tree.insert("", "end", values=(
                    person_id, name, age, "Not Specified", "", self.current_location, entry_time
                ))
                
                # Update crowd count
                current_count = int(self.crowd_var.get())
                self.crowd_var.set(str(current_count + 1))
                
                messagebox.showinfo("Success", f"✅ {name} registered quickly!")
                quick_window.destroy()
                self.update_statistics()
            else:
                messagebox.showerror("Error", "Please enter valid name and age!")
        
        tk.Button(quick_window, text="✅ Quick Register", command=submit_quick,
                 bg="#27ae60", fg="white", font=("Arial", 12)).pack(pady=20)
    
    def register_family(self):
        """Register multiple family members quickly"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        messagebox.showinfo("Family Registration", 
            "For family registration:\n\n"
            "1. Use the main data entry form\n"
            "2. Register each family member one by one\n"
            "3. Or use Quick Register multiple times\n\n"
            "Click 'Open Data Entry Form' to start.")
        self.open_qr_scanner()
    
    def submit_qr_data(self):
        """Submit data from QR scan form"""
        try:
            # Get data from form
            name = self.scan_vars["name"].get().strip()
            age = self.scan_vars["age"].get().strip()
            gender = self.scan_vars["gender"].get()
            phone = self.scan_vars["phone"].get().strip()
            address = self.scan_vars["address"].get().strip()
            
            # Validate data
            if not all([name, age, gender]):
                messagebox.showerror("Error", "Please fill Name, Age and Gender!")
                return
            
            if not age.isdigit():
                messagebox.showerror("Error", "Please enter valid age!")
                return
            
            # Add to people data
            person_id = f"P{len(self.people_data)+1:04d}"
            entry_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            
            person_data = {
                "id": person_id,
                "name": name,
                "age": age,
                "gender": gender,
                "phone": phone,
                "address": address,
                "location": self.current_location,
                "entry_time": entry_time,
                "source": "QR Form"
            }
            self.people_data.append(person_data)
            
            # Update treeview
            self.people_tree.insert("", "end", values=(
                person_id, name, age, gender, phone, self.current_location, entry_time
            ))
            
            # Update crowd count
            try:
                current_count = int(self.crowd_var.get())
                self.crowd_var.set(str(current_count + 1))
            except:
                self.crowd_var.set("1")
            
            # Auto-save to Excel if enabled
            if self.auto_save_var.get():
                self.export_people_excel(silent=True)
            
            # Close scanner window
            if self.qr_scanner_window:
                self.qr_scanner_window.destroy()
                self.qr_scanner_window = None
            
            messagebox.showinfo("Success", f"✅ {name} registered via QR form!\nID: {person_id}\nCrowd count increased to: {self.crowd_var.get()}")
            self.update_statistics()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to submit data: {str(e)}")
    
    def show_qr_stats(self):
        """Show QR registration statistics"""
        if not self.current_location:
            messagebox.showwarning("No Location", "Please select a location first!")
            return
        
        qr_registrations = len([p for p in self.people_data if p.get("source") == "QR Form" and p["location"] == self.current_location])
        quick_registrations = len([p for p in self.people_data if p.get("source") == "Quick" and p["location"] == self.current_location])
        manual_registrations = len([p for p in self.people_data if p.get("source") == "Manual" and p["location"] == self.current_location])
        total_registrations = len([p for p in self.people_data if p["location"] == self.current_location])
        
        messagebox.showinfo("Registration Statistics", 
            f"📍 Location: {self.current_location}\n\n"
            f"📊 REGISTRATION SOURCES:\n"
            f"📱 QR Form: {qr_registrations}\n"
            f"⚡ Quick: {quick_registrations}\n"
            f"📝 Manual: {manual_registrations}\n"
            f"📈 Total: {total_registrations}\n\n"
            f"👥 Current Crowd: {self.crowd_var.get()}\n"
            f"🚧 Max Capacity: {location_limit.get(self.current_location, 'N/A')}")

    # ... (Keep all other methods the same: test_alarm_sound, stop_alarm_sound, play_emergency_alarm, 
    # add_person, start_monitoring, export methods, update_statistics, load_existing_data, etc.)

    def test_alarm_sound(self):
        """Test the alarm sound with stop functionality"""
        try:
            # Load and play the emergency alarm sound
            p.mixer.music.load(r"C:\Users\Admin\Documents\mini-airplane-alarm-72478.mp3")
            p.mixer.music.set_volume(1.0)
            p.mixer.music.play(-1)  # -1 means loop indefinitely
            self.is_alarm_playing = True
            self.alarm_status_label.config(text="🔊 Alarm: PLAYING", fg='red')
            
            messagebox.showinfo("Alarm Test", 
                "✅ Emergency alarm sound playing!\n\n"
                "Click 'STOP ALARM' button to stop the sound.")

        except:
                messagebox.showwarning("Alarm", "🔇 Sound not available - Visual alert active")

    def stop_alarm_sound(self):
        """Stop the currently playing alarm sound"""
        if self.is_alarm_playing:
            # Stop pygame music
            p.mixer.music.stop()
            
            # Stop any playing sound objects
            if self.alarm_sound:
                self.alarm_sound.stop()
            
            self.is_alarm_playing = False
            self.alarm_status_label.config(text="🔇 Alarm: Stopped", fg='green')
            messagebox.showinfo("Alarm Stopped", "✅ Alarm sound has been stopped!")
        else:
            messagebox.showinfo("No Alarm", "🔇 No alarm sound is currently playing.")
    
    def play_emergency_alarm(self):
        """Play emergency alarm sound for crowd alerts"""
        if self.is_alarm_playing:
            return  # Don't play if already playing
            
        try:
            p.mixer.music.load(r"C:\Users\Admin\Documents\mini-airplane-alarm-72478.mp3")
            p.mixer.music.set_volume(0.7)
            p.mixer.music.play(-1)  # Loop indefinitely for emergencies
            self.is_alarm_playing = True
            self.alarm_status_label.config(text="🔊 Alarm: EMERGENCY", fg='red')

        except:
            # Fallback: use simple beep for emergency
            try:
                import numpy as np
                sample_rate = 44100
                duration = 2.0
                t_arr = np.linspace(0, duration, int(sample_rate * duration), False)

                # More urgent sounding fallback alarm
                freq1 = 1000
                freq2 = 1500

                tone1 = 0.4 * np.sin(2 * np.pi * freq1 * t_arr)
                tone2 = 0.4 * np.sin(2 * np.pi * freq2 * t_arr)

                alarm_sound = np.zeros_like(tone1)
                for i in range(8):  # More frequent alternation
                    start_idx = i * len(t_arr) // 8
                    end_idx = (i + 1) * len(t_arr) // 8
                    if i % 2 == 0:
                        alarm_sound[start_idx:end_idx] = tone1[start_idx:end_idx]
                    else:
                        alarm_sound[start_idx:end_idx] = tone2[start_idx:end_idx]

                alarm_sound = (alarm_sound * 32767).astype(np.int16)
                self.alarm_sound = p.sndarray.make_sound(alarm_sound.reshape(-1, 1))
                self.alarm_sound.play(-1)  # Loop indefinitely
                self.is_alarm_playing = True
                self.alarm_status_label.config(text="🔊 Alarm: EMERGENCY", fg='red')

            except:
                pass  # Silent fallback

    def add_person(self):
        """Manual person registration"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        name = self.name_var.get().strip()
        age = self.age_var.get().strip()
        gender = self.gender_var.get()
        phone = self.phone_var.get().strip()
        address = self.address_var.get().strip()
        
        if not all([name, age, gender]):
            messagebox.showerror("Error", "Please fill Name, Age and Gender!")
            return
        
        if not age.isdigit():
            messagebox.showerror("Error", "Please enter valid age!")
            return
        
        # Add to people data
        person_id = f"P{len(self.people_data)+1:04d}"
        entry_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        person_data = {
            "id": person_id,
            "name": name,
            "age": age,
            "gender": gender,
            "phone": phone,
            "address": address,
            "location": self.current_location,
            "entry_time": entry_time,
            "source": "Manual"
        }
        self.people_data.append(person_data)
        
        # Update treeview
        self.people_tree.insert("", "end", values=(
            person_id, name, age, gender, phone, self.current_location, entry_time
        ))
        
        # Update crowd count
        try:
            current_count = int(self.crowd_var.get())
            self.crowd_var.set(str(current_count + 1))
        except:
            self.crowd_var.set("1")
        
        # Auto-save to Excel if enabled
        if self.auto_save_var.get():
            self.export_people_excel(silent=True)
        
        messagebox.showinfo("Success", f"✅ {name} registered!\nID: {person_id}")
        
        # Clear fields
        self.name_var.set("")
        self.age_var.set("")
        self.gender_var.set("")
        self.phone_var.set("")
        self.address_var.set("")
        
        self.update_statistics()
    
    def start_monitoring(self):
        """Start crowd monitoring"""
        if not self.current_location:
            messagebox.showerror("Error", "Please select location first!")
            return
        
        try:
            current_crowd = int(self.crowd_var.get())
        except:
            messagebox.showerror("Error", "Enter valid crowd count!")
            return
        
        max_limit = location_limit.get(self.current_location, 100)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Update info display
        self.info_text.config(state='normal')
        self.info_text.delete('1.0', 'end')
        
        info = f"""----- LIVE CROWD REPORT -----
Time: {now}
Location: {self.current_location}
Current Crowd: {current_crowd}
Max Capacity: {max_limit}
Capacity Used: {(current_crowd/max_limit)*100:.1f}%

Members at location:
{', '.join(members.get(self.current_location, []))}

Total People Registered: {len(self.people_data)}
"""
        
        # Save crowd data
        crowd_entry = {
            "datetime": now,
            "location": self.current_location,
            "crowd_count": current_crowd,
            "max_capacity": max_limit,
            "percentage": (current_crowd/max_limit)*100
        }
        self.crowd_data.append(crowd_entry)

        # Auto-save crowd data to Excel if enabled
        if self.auto_save_var.get():
            self.export_crowd_excel(silent=True)
        
        # Determine status
        if current_crowd < max_limit * 0.7:
            status = "SAFE - Situation Normal"
            self.status_label.config(text=f"Status: {status}", bg="#27ae60")
            info += "\n>>> 🟢 SAFE <<< - Situation Normal"
            
        elif current_crowd <= max_limit * 0.9:
            status = "WARNING - Getting Crowded"
            self.status_label.config(text=f"Status: {status}", bg="#f39c12")
            info += "\n>>> 🟡 WARNING <<< - Area Getting Crowded"
            self.play_emergency_alarm()  # Play alarm for warning
            
        else:
            status = "ALERT - Overcrowded!"
            self.status_label.config(text=f"Status: {status}", bg="#e74c3c")
            info += "\n>>> 🔴 ALERT <<< - Overcrowded Zone!"
            self.play_emergency_alarm()  # Play alarm for alert
        
        self.info_text.insert('1.0', info)
        self.info_text.config(state='disabled')
        
        self.update_statistics()
        messagebox.showinfo("Monitoring Complete", 
            f"Status: {status}\n\n"
            f"Use 'STOP ALARM' button in Emergency tab to stop alarm sound if needed.")
    
    def export_people_excel(self, silent=False):
        """Export people data to Excel"""
        if not self.people_data:
            if not silent:
                messagebox.showwarning("No Data", "No people data to export!")
            return
        
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "People Data"
            
            # Headers
            headers = ["ID", "Name", "Age", "Gender", "Phone", "Address", "Location", "Entry Time", "Source"]
            ws.append(headers)
            
            # Data
            for person in self.people_data:
                ws.append([
                    person["id"],
                    person["name"],
                    person["age"],
                    person["gender"],
                    person.get("phone", ""),
                    person.get("address", ""),
                    person["location"],
                    person["entry_time"],
                    person.get("source", "Manual")
                ])
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Save file
            filename = f"people_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            wb.save(filename)
            
            if not silent:
                messagebox.showinfo("Export Success", f"✅ People data exported to:\n{filename}")
            print(f"✅ People data exported to {filename}")
            
        except Exception as e:
            if not silent:
                messagebox.showerror("Export Error", f"Failed to export: {str(e)}")
            print(f"❌ Error exporting people data: {e}")
    
    def export_crowd_excel(self, silent=False):
        """Export crowd data to Excel"""
        if not self.crowd_data:
            if not silent:
                messagebox.showwarning("No Data", "No crowd data to export!")
            return
        
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Crowd Data"
            
            # Headers
            headers = ["DateTime", "Location", "Crowd Count", "Max Capacity", "Percentage"]
            ws.append(headers)
            
            # Data
            for crowd in self.crowd_data:
                ws.append([
                    crowd["datetime"],
                    crowd["location"],
                    crowd["crowd_count"],
                    crowd["max_capacity"],
                    f"{crowd['percentage']:.1f}%"
                ])
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Save file
            filename = f"crowd_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            wb.save(filename)
            
            if not silent:
                messagebox.showinfo("Export Success", f"✅ Crowd data exported to:\n{filename}")
            print(f"✅ Crowd data exported to {filename}")
            
        except Exception as e:
            if not silent:
                messagebox.showerror("Export Error", f"Failed to export: {str(e)}")
            print(f"❌ Error exporting crowd data: {e}")
    
    def export_complete_report(self):
        """Export complete report with both datasets"""
        if not self.people_data and not self.crowd_data:
            messagebox.showwarning("No Data", "No data to export!")
            return
        
        try:
            wb = Workbook()
            
            # People Sheet
            if self.people_data:
                ws_people = wb.active
                ws_people.title = "People Data"
                headers = ["ID", "Name", "Age", "Gender", "Phone", "Address", "Location", "Entry Time", "Source"]
                ws_people.append(headers)
                
                for person in self.people_data:
                    ws_people.append([
                        person["id"], person["name"], person["age"], person["gender"],
                        person.get("phone", ""), person.get("address", ""),
                        person["location"], person["entry_time"], person.get("source", "Manual")
                    ])
                
                # Auto-adjust column widths for people sheet
                for column in ws_people.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = (max_length + 2)
                    ws_people.column_dimensions[column_letter].width = adjusted_width
            
            # Crowd Sheet
            if self.crowd_data:
                ws_crowd = wb.create_sheet("Crowd Data")
                headers = ["DateTime", "Location", "Crowd Count", "Max Capacity", "Percentage"]
                ws_crowd.append(headers)
                
                for crowd in self.crowd_data:
                    ws_crowd.append([
                        crowd["datetime"], crowd["location"], crowd["crowd_count"],
                        crowd["max_capacity"], f"{crowd['percentage']:.1f}%"
                    ])
                
                # Auto-adjust column widths for crowd sheet
                for column in ws_crowd.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = (max_length + 2)
                    ws_crowd.column_dimensions[column_letter].width = adjusted_width
            
            # Summary Sheet
            ws_summary = wb.create_sheet("Summary")
            ws_summary.append(["CROWD MANAGEMENT SYSTEM - COMPLETE REPORT"])
            ws_summary.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
            ws_summary.append([])
            ws_summary.append(["STATISTICS"])
            ws_summary.append([f"Total People Registered: {len(self.people_data)}"])
            ws_summary.append([f"Total Crowd Records: {len(self.crowd_data)}"])
            ws_summary.append([f"Current Location: {self.current_location}"])
            ws_summary.append([f"Current Crowd: {self.crowd_var.get()}"])
            
            # Auto-adjust column widths for summary sheet
            for column in ws_summary.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                ws_summary.column_dimensions[column_letter].width = adjusted_width
            
            # Save file
            filename = f"complete_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            wb.save(filename)
            
            messagebox.showinfo("Export Success", f"✅ Complete report exported to:\n{filename}\n\nIncludes: People Data, Crowd Data, Summary")
            
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export: {str(e)}")
    
    def update_statistics(self):
        """Update statistics display"""
        stats = f"""SYSTEM STATISTICS 📊

People Registered: {len(self.people_data)}
Crowd Records: {len(self.crowd_data)}
Current Location: {self.current_location or 'Not set'}
Current Crowd Count: {self.crowd_var.get()}

Gender Distribution:
• Male: {len([p for p in self.people_data if p['gender'] == 'Male'])}
• Female: {len([p for p in self.people_data if p['gender'] == 'Female'])}  
• Other: {len([p for p in self.people_data if p['gender'] == 'Other'])}

Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"""
        
        self.stats_text.delete('1.0', 'end')
        self.stats_text.insert('1.0', stats)
    
    def load_existing_data(self):
        """Load existing data from Excel files if available"""
        try:
            # Load people data from Excel
            excel_files = [f for f in os.listdir('.') if f.startswith('people_data') and f.endswith('.xlsx')]
            if excel_files:
                # Get the most recent people data file
                latest_people_file = max(excel_files, key=os.path.getctime)
                wb = openpyxl.load_workbook(latest_people_file)
                ws = wb.active
                
                # Skip header row
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row[0]:  # Check if ID exists
                        person_data = {
                            "id": row[0],
                            "name": row[1],
                            "age": str(row[2]),
                            "gender": row[3],
                            "phone": row[4] or "",
                            "address": row[5] or "",
                            "location": row[6],
                            "entry_time": row[7],
                            "source": row[8] if len(row) > 8 else "Manual"
                        }
                        self.people_data.append(person_data)
                        self.people_tree.insert("", "end", values=(
                            row[0], row[1], row[2], row[3], row[4] or "", row[6], row[7]
                        ))
                print(f"✅ Loaded {len(self.people_data)} people from Excel")
            
            # Load crowd data from Excel
            crowd_files = [f for f in os.listdir('.') if f.startswith('crowd_data') and f.endswith('.xlsx')]
            if crowd_files:
                # Get the most recent crowd data file
                latest_crowd_file = max(crowd_files, key=os.path.getctime)
                wb = openpyxl.load_workbook(latest_crowd_file)
                ws = wb.active
                
                # Skip header row
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row[0]:  # Check if datetime exists
                        # Parse percentage back to float
                        percentage_str = row[4]
                        percentage = float(percentage_str.replace('%', '')) if percentage_str else 0
                        
                        crowd_data = {
                            "datetime": row[0],
                            "location": row[1],
                            "crowd_count": row[2],
                            "max_capacity": row[3],
                            "percentage": percentage
                        }
                        self.crowd_data.append(crowd_data)
                print(f"✅ Loaded {len(self.crowd_data)} crowd records from Excel")
            
            self.update_statistics()
            print("✅ Existing data loaded successfully!")
            
        except Exception as e:
            print(f"⚠ No existing data or error loading: {e}")
    
    def run(self):
        self.root.mainloop()

# Run the application
if __name__ == "__main__":
    print("Starting Crowd Alerting System...")
    app = CrowdSystem()
    app.run()