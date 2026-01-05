import json
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import can
import cantools
import threading
import time
import requests
from tkinter.scrolledtext import ScrolledText
from PIL import Image, ImageTk
import webbrowser
from datetime import datetime

from urllib.parse import urlencode

from openpyxl.reader.excel import load_workbook
from openpyxl.workbook import Workbook

AUTO_TRANSMIT_IDS = [
    0x104, 0x106, 0x108, 0x160, 0x180, 0x197, 0x230, 0x232, 0x284,
    0x286, 0x288, 0x28B, 0x2B5, 0x300, 0x302, 0x431, 0x434, 0x437, 0x43D,
    0x443, 0x449, 0x455, 0x480, 0x490, 0x4FA, 0x4FC, 0x513, 0x536, 0x5B7
]

# Global variables
db = None
bus = None
selected_ids = {}
spn_entries = {}
sending = False
send_thread = None
odometer_tx_value = 0
speed_tx_value = 0
engspd_ems_tx_value = 0

# Constants
ODOMETER_MAX = 16777214
VEHICLE_SPEED_MAX = 127.96875
EngSpd_EMS = 16383
TRANSMIT_INTERVAL = 10  # seconds
API_REFRESH_INTERVAL = 10  # seconds
VALIDATE_INTERVAL = 10  # 10 milliseconds


class CANTransmitter:
    def __init__(self):
        self.bus = None
        self.initialize_pcan()

    def initialize_pcan(self):
        try:
            self.bus = can.interface.Bus(
                channel='PCAN_USBBUS1',
                interface='pcan',
                bitrate=500000,
                receive_own_messages=True
            )
            return True
        except Exception as e:
            messagebox.showerror("PCAN Error", f"Failed to initialize PCAN:\n{e}")
            return False

    def send_message(self, msg):
        if not self.bus:
            return False
        try:
            self.bus.send(msg)
            return True
        except Exception as e:
            print(f"Transmission error: {e}")
            return False

    def shutdown(self):
        if self.bus:
            self.bus.shutdown()


class ModernUI:
    def __init__(self, root):
        self.root = root
        self.setup_ui()
        self.transmitter = CANTransmitter()

        self.busy = None
        self.bus = None
        self.message = None
        # Counters
        self.tx_count = 0
        self.rx_count = 0
        self.error_count = 0

        self.start_datetime = None
        self.end_datetime = None

        self.validation_packet_count = 0
        self.last_validation_hash = None

        # Style configuration
        self.style = ttk.Style()
        self.style.configure('TFrame', background='#f0f0f0')
        self.style.configure('TLabel', background='#f0f0f0', font=('Segoe UI', 10))
        self.style.configure('TButton', font=('Segoe UI', 10))
        self.style.configure('TNotebook', background='#f0f0f0')
        self.style.configure('TNotebook.Tab', font=('Segoe UI', 10))
        self.auto_transmit_160 = tk.BooleanVar(value=False)

        # Variables
        self.auto_increment_odo = tk.BooleanVar(value=False)
        self.auto_increment_speed = tk.BooleanVar(value=False)
        self.auto_increment_engspd_ems = tk.BooleanVar(value=False)
        self.can_id_var = tk.StringVar()
        self.vin_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Status: Disconnected")
        self.tx_count_var = tk.StringVar(value="Messages Sent: 0")
        self.rx_count_var = tk.StringVar(value="Messages Received: 0")
        self.error_count_var = tk.StringVar(value="Errors: 0")
        self.auto_transmit_160 = tk.BooleanVar(value=False)
        self.manual_selections = {}

        # Status bar
        status_bar = ttk.Frame(self.root)
        status_bar.pack(fill=tk.X, padx=10, pady=(0, 10))

        ttk.Label(status_bar, textvariable=self.status_var).pack(side=tk.LEFT)
        ttk.Label(status_bar, textvariable=self.tx_count_var).pack(side=tk.LEFT, padx=20)
        ttk.Label(status_bar, textvariable=self.rx_count_var).pack(side=tk.LEFT, padx=20)
        ttk.Label(status_bar, textvariable=self.error_count_var).pack(side=tk.LEFT, padx=20)

        # Main content frame
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # Left panel - Configuration
        left_panel = ttk.Frame(main_frame, width=400)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        # Configuration notebook
        config_notebook = ttk.Notebook(left_panel)
        config_notebook.pack(fill=tk.BOTH, expand=True)

        # DBC Configuration tab
        dbc_tab = ttk.Frame(config_notebook)
        config_notebook.add(dbc_tab, text="DBC Configuration")



        ttk.Label(dbc_tab, text="Select CAN ID:").pack(anchor='w', pady=(8, 0))
        self.can_id_dropdown = ttk.Combobox(dbc_tab, textvariable=self.can_id_var, state="readonly")
        self.can_id_dropdown.bind("<<ComboboxSelected>>", self.update_spn_fields)
        self.can_id_dropdown.pack(fill=tk.X, pady=3)

        auto_frame = ttk.Frame(dbc_tab)
        auto_frame.pack(fill=tk.X, pady=5)

        ttk.Radiobutton(
            auto_frame,
            text="Auto Transmit",
            variable=self.auto_transmit_160,
            value=True,
            command=self.toggle_auto_transmit
        ).pack(side=tk.LEFT)

        # Signals frame with scrollbar
        signals_frame = ttk.Frame(dbc_tab)
        signals_frame.pack(fill=tk.BOTH, expand=True, pady=3)

        canvas = tk.Canvas(signals_frame, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(signals_frame, orient="vertical", command=canvas.yview)
        self.spn_frame = ttk.Frame(canvas)

        self.spn_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.spn_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # VIN Configuration tab
        vin_tab = ttk.Frame(config_notebook)
        config_notebook.add(vin_tab, text="VIN & API")

        ttk.Label(vin_tab, text="VIN Number:").pack(anchor='w', pady=(10, 0))
        ttk.Entry(vin_tab, textvariable=self.vin_var).pack(fill=tk.X, pady=5)

        # ttk.Button(vin_tab, text="Fetch API Data", command=self.fetch_and_display_odometer).pack(fill=tk.X, pady=5)

        # Selected Messages frame
        # === INSIDE dbc_tab ===

        # Selected Messages frame
        selected_frame = ttk.LabelFrame(dbc_tab, text="Selected Messages")
        selected_frame.pack(fill=tk.X, pady=(5, 0), padx=5)

        self.selected_listbox = tk.Listbox(selected_frame, height=6, font=('Consolas', 9))
        self.selected_listbox.pack(fill=tk.BOTH, expand=True, padx=5, pady=3)

        btn_frame = ttk.Frame(selected_frame)
        btn_frame.pack(fill=tk.X, pady=5, padx=5)

        ttk.Button(btn_frame, text="Add", command=self.add_selected_id).pack(side=tk.LEFT, expand=True, padx=2)
        ttk.Button(btn_frame, text="Remove", command=self.remove_selected_id).pack(side=tk.LEFT, expand=True, padx=2)
        ttk.Button(btn_frame, text="Clear All", command=self.clear_selected_ids).pack(side=tk.LEFT, expand=True, padx=2)

        # Control buttons (Start/Stop Transmission)
        control_frame = ttk.Frame(dbc_tab)
        control_frame.pack(anchor='nw', fill=tk.X, pady=(5, 5), padx=5)

        self.start_btn = tk.Button(
            control_frame,
            text="Start Transmission",
            command=self.start_transmission,
            bg='green',
            fg='Black',
            font=('Segoe UI', 10)
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.stop_btn = tk.Button(
            control_frame,
            text="Stop Transmission",
            command=self.stop_transmission,
            bg='red',
            fg='Black',
            state=tk.DISABLED,
            font=('Segoe UI', 10)
        )
        self.stop_btn.pack(side=tk.LEFT)

        # Load DBC File Button (now below start/stop)
        tk.Button(
            dbc_tab,
            text="Load DBC File",
            command=self.browse_dbc_file,
            bg="#2196F3",
            fg="Black",
            font=('Segoe UI', 10),
            relief=tk.FLAT
        ).pack(fill=tk.X, pady=5, padx=5)

        # Right panel - Output
        right_panel = ttk.Frame(main_frame)
        right_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Output notebook
        output_notebook = ttk.Notebook(right_panel)
        output_notebook.pack(fill=tk.BOTH, expand=True)
        #
        # # CAN Output tab
        can_tab = ttk.Frame(output_notebook)
        output_notebook.add(can_tab, text="CAN Messages")

        self.can_output = ScrolledText(can_tab, wrap=tk.WORD, font=('Consolas', 9))
        self.can_output.pack(fill=tk.BOTH, expand=True)
        self.can_output.tag_config('tx', foreground='blue')
        self.can_output.tag_config('rx', foreground='green')
        self.can_output.tag_config('error', foreground='red')

        # # API Output tab
        # api_tab = ttk.Frame(output_notebook)
        # output_notebook.add(api_tab, text="API Data")
        #
        # self.api_output = ScrolledText(api_tab, wrap=tk.WORD, font=('Consolas', 9))
        # self.api_output.pack(fill=tk.BOTH, expand=True)
        # self.api_output.tag_config('bold', font=('Consolas', 9, 'bold'))
        # self.api_output.tag_config('error', foreground='red')

        # # Dashboard tab
        # dashboard_tab = ttk.Frame(output_notebook)
        # output_notebook.add(dashboard_tab, text="Dashboard")
        #
        # ttk.Label(dashboard_tab, text="Transmission Statistics", font=('Segoe UI', 12, 'bold')).pack(anchor='w',
        #                                                                                              pady=10)
        #
        # stats_frame = ttk.Frame(dashboard_tab)
        # stats_frame.pack(fill=tk.X, pady=10)
        #
        # ttk.Label(stats_frame, text="Messages Sent:").grid(row=0, column=0, sticky='w', padx=10)
        # self.tx_count_label = ttk.Label(stats_frame, text="0", font=('Segoe UI', 12, 'bold'))
        # self.tx_count_label.grid(row=0, column=1, sticky='w')
        #
        # ttk.Label(stats_frame, text="Messages Received:").grid(row=1, column=0, sticky='w', padx=10)
        # self.rx_count_label = ttk.Label(stats_frame, text="0", font=('Segoe UI', 12, 'bold'))
        # self.rx_count_label.grid(row=1, column=1, sticky='w')
        #
        # ttk.Label(stats_frame, text="Transmission Errors:").grid(row=2, column=0, sticky='w', padx=10)
        # self.error_count_label = ttk.Label(stats_frame, text="0", font=('Segoe UI', 12, 'bold'))
        # self.error_count_label.grid(row=2, column=1, sticky='w')

        # Validate Data tab
        validate_tab = ttk.Frame(output_notebook)
        output_notebook.add(validate_tab, text="Validate Data")

        # Control frame for telemetry
        validate_control_frame = ttk.Frame(validate_tab)
        validate_control_frame.pack(fill=tk.X, pady=5)

        self.validate_output = ScrolledText(validate_tab, wrap=tk.WORD, font=('Consolas', 9))
        self.validate_output.pack(fill=tk.BOTH, expand=True)
        self.validate_output.tag_config('bold', font=('Consolas', 9, 'bold'))
        self.validate_output.tag_config('match', foreground='green')
        self.validate_output.tag_config('mismatch', foreground='red')
        self.validate_output.tag_config('error', foreground='orange')
        self.validate_output.tag_config('timestamp', foreground='blue')

        # Telemetry Data tab
        telemetry_tab = ttk.Frame(output_notebook)
        output_notebook.add(telemetry_tab, text="Telemetry Data")

        # Control frame for telemetry
        telemetry_control_frame = ttk.Frame(telemetry_tab)
        telemetry_control_frame.pack(fill=tk.X, pady=5)

        # self.telemetry_start_btn = ttk.Button(
        #     telemetry_control_frame,
        #     text="Start Auto-Refresh",
        #     command=self.start_telemetry_refresh,
        #     style='Accent.TButton'
        # )
        # self.telemetry_start_btn.pack(side=tk.LEFT, padx=5)

        # self.telemetry_stop_btn = ttk.Button(
        #     telemetry_control_frame,
        #     text="Stop Auto-Refresh",
        #     command=self.stop_telemetry_refresh,
        #     style='Stop.TButton',
        #     state=tk.DISABLED
        # )
        # self.telemetry_stop_btn.pack(side=tk.LEFT, padx=5)

        self.telemetry_count_label = ttk.Label(
            telemetry_control_frame,
            text="Packets Received at Server: 0",
            font=('Segoe UI', 10, 'bold')
        )
        self.telemetry_count_label.pack(side=tk.RIGHT, padx=10)

        self.validation_count_label = ttk.Label(
            validate_control_frame,
            text="Packets Received at Server: 0",
            font=('Segoe UI', 10, 'bold')
        )
        self.validation_count_label.pack(side=tk.RIGHT, padx=10)

        # Telemetry output
        self.telemetry_output = ScrolledText(
            telemetry_tab,
            wrap=tk.WORD,
            font=('Consolas', 9)
        )
        self.telemetry_output.pack(fill=tk.BOTH, expand=True)
        self.telemetry_output.tag_config('timestamp', foreground='blue')
        self.telemetry_output.tag_config('count', foreground='green')
        self.telemetry_output.tag_config('error', foreground='red')

        # Telemetry variables
        self.telemetry_refresh = False
        self.telemetry_thread = None
        self.telemetry_packet_count = 0
        self.last_telemetry_data = None
        self.last_telemetry_timestamp = None

        # Auto-validation variables
        self.auto_validate = False


        self.validate_thread = None

        # Configure styles
        self.style.configure('Accent.TButton', foreground='white', background='#4CAF50')
        self.style.configure('Start.TButton', foreground='white', background='#2196F3')
        self.style.configure('Stop.TButton', foreground='white', background='#F44336')
        self.style.map('Accent.TButton', background=[('active', '#45a049')])
        self.style.map('Start.TButton', background=[('active', '#0b7dda')])
        self.style.map('Stop.TButton', background=[('active', '#d32f2f')])

        supervision_tab = ttk.Frame(output_notebook)
        output_notebook.add(supervision_tab, text="Supervision Data")

        # Control frame for telemetry
        supervision_control_frame = ttk.Frame(supervision_tab)
        supervision_control_frame.pack(fill=tk.X, pady=5)

        self.supervision_output = ScrolledText(supervision_tab, wrap=tk.WORD, font=('Consolas', 9))
        self.supervision_output.pack(fill=tk.BOTH, expand=True)
        self.supervision_output.tag_config('bold', font=('Consolas', 9, 'bold'))
        self.supervision_output.tag_config('match', foreground='green')
        self.supervision_output.tag_config('mismatch', foreground='red')
        self.supervision_output.tag_config('error', foreground='orange')
        self.supervision_output.tag_config('timestamp', foreground='blue')
        # Start auto-validation when VIN changes
        self.vin_var.trace_add('write', self.handle_vin_change)
        self.start_request_and_poll_thread()

    def toggle_auto_transmit(self):
        if self.auto_transmit_160.get():
            self.enable_auto_transmit()
        else:
            self.disable_auto_transmit()

    def enable_auto_transmit(self):
        try:
            if not db:
                messagebox.showerror("Error", "No DBC file loaded")
                self.auto_transmit_160.set(False)
                return

            # Store current manual selections

            self.manual_selections = selected_ids.copy()

            # Clear and set up auto-transmit IDs
            selected_ids.clear()
            for can_id in AUTO_TRANSMIT_IDS:
                message = db.get_message_by_frame_id(can_id)
                if message:
                    selected_ids[can_id] = {signal.name: 1 for signal in message.signals}

            self.update_selected_listbox()
            self.validate_data()

            if not sending:
                self.start_transmission()

        except Exception as e:
            messagebox.showerror("Error", f"Failed to enable auto-transmit: {e}")
            self.auto_transmit_160.set(False)

    def disable_auto_transmit(self):
        # Restore manual selections if they existed
        if hasattr(self, 'manual_selections'):
            selected_ids.clear()
            selected_ids.update(self.manual_selections)
            delattr(self, 'manual_selections')
        else:
            transmitted_ids = [id for id in AUTO_TRANSMIT_IDS if id in selected_ids]
            for can_id in transmitted_ids:
                if can_id not in self.manual_selections:
                    del selected_ids[can_id]

        self.update_selected_listbox()

    def setup_ui(self):
        self.root.title("CAN Message Transmitter Pro")
        self.root.geometry("1400x900")
        self.root.minsize(1200, 800)
        self.root.configure(bg='#f0f0f0')

        # Header Frame
        header_frame = ttk.Frame(self.root)
        header_frame.pack(fill=tk.X, padx=10, pady=10)

        # Logo and title
        try:
            logo_img = Image.open("logo.png").resize((40, 40))
            self.logo = ImageTk.PhotoImage(logo_img)
            logo_label = tk.Label(header_frame, image=self.logo, bg='#f0f0f0')
            logo_label.pack(side=tk.LEFT, padx=5)
        except:
            pass

        title_label = ttk.Label(header_frame, text="A2T Data Analysis Utility",
                                font=('Segoe UI', 14, 'bold'))
        title_label.pack(side=tk.LEFT, padx=550)

    def handle_vin_change(self, *args):
        """Handle changes to VIN field"""
        vin = self.vin_var.get().strip()
        if vin and selected_ids:
            self.start_auto_validation()
        else:
            self.stop_auto_validation()

    def start_auto_validation(self):
        """Start automatic validation of data"""
        if self.auto_validate:
            return

        self.auto_validate = True
        self.validate_thread = threading.Thread(
            target=self.auto_validate_loop,
            daemon=True
        )
        self.validate_thread.start()

    def stop_auto_validation(self):
        """Stop automatic validation of data"""
        self.auto_validate = False
        if self.validate_thread and self.validate_thread.is_alive():
            self.validate_thread.join(0.1)

    def auto_validate_loop(self):
        """Thread function for continuous validation"""
        while self.auto_validate:
            try:
                self.validate_data()
                time.sleep(VALIDATE_INTERVAL)
            except Exception as e:
                self.root.after(0, self.validate_output.insert, tk.END,
                                f"Validation error: {e}\n", 'error')
                time.sleep(VALIDATE_INTERVAL)

    def update_counters(self):
        """Update both status bar and dashboard counters"""
        # Update status bar
        self.tx_count_var.set(f"Messages Sent: {self.tx_count}")
        self.rx_count_var.set(f"Messages Received: {self.rx_count}")
        self.error_count_var.set(f"Errors: {self.error_count}")

        # # Update dashboard labels
        # self.tx_count_label.config(text=str(self.tx_count))
        # self.rx_count_label.config(text=str(self.rx_count))
        # self.error_count_label.config(text=str(self.error_count))

    def browse_dbc_file(self):
        file_path = filedialog.askopenfilename(title="Select DBC File", filetypes=[("DBC files", "*.dbc")])
        if file_path:
            try:
                global db
                db = cantools.database.load_file(file_path, strict=False)
                can_ids = sorted([f"0x{msg.frame_id:X}" for msg in db.messages])
                self.can_id_dropdown['values'] = can_ids
                if can_ids:
                    self.can_id_var.set(can_ids[0])
                messagebox.showinfo("Success", "DBC file loaded successfully")
            except Exception as e:
                messagebox.showerror("DBC Load Error", f"Failed to load DBC:\n{e}")

    def update_spn_fields(self, event=None):
        for widget in self.spn_frame.winfo_children():
            widget.destroy()

        spn_entries.clear()

        try:
            can_id = int(self.can_id_var.get(), 16)
        except (ValueError, TypeError):
            return

        if db is None:
            return

        message = db.get_message_by_frame_id(can_id)
        if not message:
            return

        for signal in message.signals:
            row = ttk.Frame(self.spn_frame)
            row.pack(anchor='w', padx=10, pady=2)

            ttk.Label(row, text=signal.name, width=25).pack(side='left')
            entry = ttk.Entry(row, width=15)
            entry.pack(side='left')
            spn_entries[signal.name] = entry

            if signal.unit:
                ttk.Label(row, text=signal.unit).pack(side='left')

            if signal.name == "OdoValDiag":
                ttk.Checkbutton(row, text="Auto Increment", variable=self.auto_increment_odo).pack(side='left')

            elif signal.name == "EngSpd_EMS":
                ttk.Checkbutton(row, text="Auto Increment", variable=self.auto_increment_engspd_ems).pack(side='left')

            elif signal.name == "VehSpdEMS":
                ttk.Checkbutton(row, text="Auto Increment", variable=self.auto_increment_speed).pack(side='left')

    # def add_selected_id(self):
    #     try:
    #         can_id = int(self.can_id_var.get(), 16)
    #     except ValueError:
    #         messagebox.showerror("Error", "Invalid CAN ID format")
    #         return
    #
    #     values = {}
    #     for signal, entry in spn_entries.items():
    #         val = entry.get().strip()
    #         try:
    #             numeric_val = float(val) if val else 0.0
    #         except ValueError:
    #             messagebox.showerror("Error", f"Invalid value for {signal}")
    #             return
    #         values[signal] = numeric_val
    #
    #     selected_ids[can_id] = values
    #     self.update_selected_listbox()

    def add_selected_id(self):
        # Don't allow manual additions while in auto-transmit mode
        if self.auto_transmit_160.get():
            messagebox.showwarning("Warning", "Cannot add IDs manually while auto-transmit is active")
            return

        try:
            can_id = int(self.can_id_var.get(), 16)
        except ValueError:
            messagebox.showerror("Error", "Invalid CAN ID format")
            return

        try:
            message = db.get_message_by_frame_id(can_id)
            if not message:
                messagebox.showerror("Error", f"CAN ID 0x{can_id:X} not found in DBC")
                return

            values = {}
            for signal, entry in spn_entries.items():
                # Skip signals that aren't part of this message
                if can_id == 0x280 and signal in ['FuelConsCNG', 'FuelConsDiesel']:
                    continue

                val = entry.get().strip()
                try:
                    numeric_val = float(val) if val else 0.0
                except ValueError:
                    messagebox.showerror("Error", f"Invalid value for {signal}")
                    return
                values[signal] = numeric_val

            selected_ids[can_id] = values
            self.update_selected_listbox()

            # Start auto-validation if VIN is present
            if self.vin_var.get().strip():
                self.start_auto_validation()

        except Exception as e:
            messagebox.showerror("Error", f"Failed to add CAN ID: {e}")

    def update_selected_listbox(self):
        self.selected_listbox.delete(0, tk.END)

        for can_id, signals in selected_ids.items():
            entry_str = f"0x{can_id:X}: "
            signal_strs = []

            for signal, value in signals.items():
                if isinstance(value, float):
                    if value.is_integer():
                        value_str = f"{int(value)}"
                    else:
                        value_str = f"{value:.2f}"
                else:
                    value_str = str(value)

                signal_strs.append(f"{signal}={value_str}")

            entry_str += ", ".join(signal_strs)
            self.selected_listbox.insert(tk.END, entry_str)

    def remove_selected_id(self):
        selected = self.selected_listbox.curselection()
        if selected:
            key = list(selected_ids.keys())[selected[0]]
            del selected_ids[key]
            self.update_selected_listbox()

            # Stop validation if no more selected IDs
            if not selected_ids:
                self.stop_auto_validation()

    def clear_selected_ids(self):
        selected_ids.clear()
        self.update_selected_listbox()
        self.stop_auto_validation()

    def setup_auto_transmit_160(self):
        if self.auto_transmit_160.get():
            try:
                # Get the exact signal names from the DBC file
                message = db.get_message_by_frame_id(0x160)
                if not message:
                    messagebox.showerror("Error", "CAN ID 0x160 not found in DBC file")
                    self.auto_transmit_160.set(False)
                    return

                # Create a dictionary with default values for all signals in the message
                signals_160 = {signal.name: 0 for signal in message.signals}

                # Set specific signals to 1 (using exact names from DBC)
                signals_to_set = {
                    "Ignition_Signal": 1,  # Note the underscore
                    "Crank_Signal": 1,
                    "ClutpressStateEMS": 1,
                    "ClutpressStateEMSStatus": 1,
                    "TCsDTcAck": 1,
                    "BrkLightSig": 1,
                    "BrkRedSt": 1,
                    "BrkSt": 1
                }

                # Update only the signals that exist in the message
                for signal_name, value in signals_to_set.items():
                    if signal_name in signals_160:
                        signals_160[signal_name] = value

                # Add to selected_ids if not already there
                if 0x160 not in selected_ids:
                    selected_ids[0x160] = signals_160
                    self.update_selected_listbox()

                # Start transmission if not already running
                if not sending:
                    self.start_transmission()

            except Exception as e:
                messagebox.showerror("Error", f"Failed to setup auto transmit: {e}")
                self.auto_transmit_160.set(False)
        else:
            # Remove CAN ID 160 if it exists
            if 0x160 in selected_ids:
                del selected_ids[0x160]
                self.update_selected_listbox()

    def get_signal_names_for_id(self, can_id):
        """Helper method to get all signal names for a given CAN ID"""
        try:
            message = db.get_message_by_frame_id(can_id)
            if message:
                return [signal.name for signal in message.signals]
            return []
        except:
            return []

    def transmit_loop(self):
        global sending, odometer_tx_value, speed_tx_value, engspd_ems_tx_value

        while sending:
            if not self.transmitter.bus:
                print("CAN bus not available - attempting reconnection")
                if not self.transmitter.initialize_pcan():
                    time.sleep(1)
                    continue

            for can_id, signals in selected_ids.items():
                if not sending:
                    break

                # Copy and possibly modify the signal values for transmission
                working_signals = signals.copy()

                # Auto-increment logic
                if can_id == 0x160 and can_id in AUTO_TRANSMIT_IDS:
                    working_signals = signals.copy()  # Use original values
                else:
                    # Copy and possibly modify the signal values for transmission
                    working_signals = signals.copy()

                if self.auto_increment_engspd_ems.get() and 'EngSpd_EMS' in working_signals:
                    working_signals['EngSpd_EMS'] = engspd_ems_tx_value
                    engspd_ems_tx_value = (engspd_ems_tx_value + 5) % (EngSpd_EMS + 1)

                if self.auto_increment_odo.get() and 'OdoValDiag' in working_signals:
                    working_signals['OdoValDiag'] = odometer_tx_value
                    odometer_tx_value = (odometer_tx_value + 5) % (ODOMETER_MAX + 1)

                if self.auto_increment_speed.get() and 'VehSpdEMS' in working_signals:
                    working_signals['VehSpdEMS'] = speed_tx_value
                    speed_tx_value = (speed_tx_value + 1) % (VEHICLE_SPEED_MAX + 1)

                try:
                    # Get message object from DBC
                    message = db.get_message_by_frame_id(can_id)
                    data = message.encode(working_signals)
                    msg = can.Message(
                        arbitration_id=can_id,
                        data=data,
                        is_extended_id=False
                    )

                    if self.transmitter.send_message(msg):
                        self.tx_count += 1
                        self.update_counters()
                        self.can_output.insert(tk.END, f"TX: ID=0x{can_id:X}, Data={data.hex().upper()}\n", 'tx')
                        self.can_output.see(tk.END)

                    # Filter signals to only those defined in the DBC
                    valid_signals = {sig.name for sig in message.signals}
                    filtered_signals = {k: v for k, v in working_signals.items() if k in valid_signals}

                    if all(val == 0.0 for val in filtered_signals.values()):
                        continue  # Skip if everything is zero

                    data = message.encode(filtered_signals)

                    msg = can.Message(
                        arbitration_id=can_id,
                        data=data,
                        is_extended_id=False
                    )

                    if self.transmitter.send_message(msg):
                        self.tx_count += 1
                        self.update_counters()
                        self.can_output.insert(tk.END, f"TX: ID=0x{can_id:X}, Data={data.hex().upper()}\n", 'tx')
                        self.can_output.see(tk.END)

                except Exception as e:
                    self.error_count += 1
                    self.update_counters()
                    self.can_output.insert(tk.END, f"Error: {e}\n", 'error')
                    self.can_output.see(tk.END)

            time.sleep(TRANSMIT_INTERVAL)

    def start_transmission(self):
        global sending, send_thread

        self.start_datetime = datetime.now()

        self.fetch_and_display_odometer()

        if not db:
            messagebox.showerror("Error", "No DBC file loaded")
            return

        if not selected_ids:
            messagebox.showerror("Error", "No CAN IDs selected for transmission")
            return

        if sending:
            return

        sending = True
        self.status_var.set("Status: TRANSMITTING")
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)

        # Clear previous data and start fresh
        self.telemetry_output.delete(1.0, tk.END)
        self.telemetry_packet_count = 0
        self.telemetry_count_label.config(text=f"Packets Received at Server: {self.telemetry_packet_count}")

        # Clear previous data and start fresh
        self.validate_output.delete(1.0, tk.END)
        self.validation_packet_count = 0
        self.validation_count_label.config(text=f"Packets Received at Server: {self.validation_packet_count}")

        # Initialize last data tracking
        self.last_telemetry_data = None
        self.last_telemetry_timestamp = None
        self.telemetry_refresh = True

        send_thread = threading.Thread(target=self.transmit_loop, daemon=True)
        send_thread.start()

        # Start the telemetry thread
        self.telemetry_thread = threading.Thread(
            target=self.telemetry_refresh_loop,
            daemon=True
        )
        self.telemetry_thread.start()

    def stop_transmission(self):
        global sending

        self.telemetry_refresh = False

        self.end_datetime = datetime.now()

        sending = False
        self.status_var.set("Status: IDLE")
        self.start_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        if self.auto_transmit_160.get():
            self.auto_transmit_160.set(False)


    def fetch_and_display_odometer(self):
        try:
            vin = self.vin_var.get().strip()
            if not vin:
                messagebox.showerror("Error", "Please enter a VIN number")
                return

            CA_CERT = r"ca.pem"
            CLIENT_CERT = r"cc.pem"
            CLIENT_KEY = r"ck.pem"
            API_URL = f"https://aepltest.accoladeelectronics.com:8100/cvISOGenericCANProtobuf/getCvISOGenericCANProtobufDataWithTLS?topic=/device/{vin}/MQTTPROTOBUF/cvISOgenericCAN"

            response = requests.get(API_URL, cert=(CLIENT_CERT, CLIENT_KEY), verify=False)
            response.raise_for_status()
            json_data = response.json()

            # self.api_output.delete(1.0, tk.END)
            # self.api_output.insert(tk.END, f"API Response for VIN: {vin}\n\n", 'bold')
            # self.api_output.insert(tk.END, json.dumps(json_data, indent=2))

            # print("sorted data", json_data)

            # Loop through each result entry
            for entry in json_data['result']:
                samples = entry['cvISOGenericCANProtobufData']['vehicleisogenericcanpayload']['genericcan'][
                    'sampledataisogenericList']

                for sample in samples:
                    identifiers = sample['identifierdlcdataisogenericList']
                    for item in identifiers:
                        identifier = item['identifier']
                        dlc = item['dlc']
                        can_data = item['data']
                        # print(f"Identifier: {identifier}, DLC: {dlc}, Data: {can_data}")

                        # self.api_output.insert(tk.END, f"Identifier: {identifier}, DLC: {dlc}, Data: {can_data}\n")

        except requests.exceptions.RequestException as e:
            print(f"\\nAPI Error: {e}", 'error')

    def validate_data(self):
        try:
            vin = self.vin_var.get().strip()
            if not vin or not selected_ids:
                return

            if not hasattr(self, 'start_datetime') or self.start_datetime is None:
                self.validate_output.insert("1.0",
                                            "Start time not recorded. Please press 'Start Transmission' first.\n\n",
                                            'error')
                return

            #self.validate_output.insert(tk.END, f"{self.message}\n")

            if self.auto_transmit_160.get():
                self.validate_output.insert(tk.END, "\n(Auto-transmit mode active)\n", 'bold')
                for can_id in AUTO_TRANSMIT_IDS:
                    if can_id not in selected_ids:
                        try:
                            message = db.get_message_by_frame_id(can_id)
                            if message:
                                selected_ids[can_id] = {signal.name: 1 for signal in message.signals}
                        except:
                            continue

            from urllib.parse import urlencode
            start_date = self.start_datetime.strftime("%d/%m/%Y")
            start_time = self.start_datetime.strftime("%I:%M:%S %p")
            end_datetime = datetime.now()
            end_date = end_datetime.strftime("%d/%m/%Y")
            end_time = end_datetime.strftime("%I:%M:%S %p")

            query_params = {
                "topic": f"/device/{vin}/MQTTPROTOBUF/cvISOgenericCAN",
                "startDate": start_date,
                "startTime": start_time,
                "endDate": end_date,
                "endTime": end_time
            }

            api_base = "https://aepltest.accoladeelectronics.com:8100/cvISOGenericCANProtobuf/getCvISOGenericCANProtobufDataWithTLS"
            API_URL = f"{api_base}?{urlencode(query_params)}"

            CA_CERT = r"ca.pem"
            CLIENT_CERT = r"cc.pem"
            CLIENT_KEY = r"ck.pem"

            response = requests.get(API_URL, cert=(CLIENT_CERT, CLIENT_KEY), verify=False)
            response.raise_for_status()
            server_data = response.json()

            current_hash = hash(json.dumps(server_data, sort_keys=True))
            if not hasattr(self, 'last_validation_hash'):
                self.last_validation_hash = None
            if not hasattr(self, 'validation_packet_count'):
                self.validation_packet_count = 0

            is_new_packet = current_hash != self.last_validation_hash

            if is_new_packet:
                self.validation_packet_count += 1
                self.last_validation_hash = current_hash
                packet_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                self.validation_count_label.config(
                    text=f"Packets Received at Server: {self.validation_packet_count}"
                )

                date_str = datetime.now().strftime("%Y-%m-%d")
                file_name = f"validation_log_{vin}_{date_str}.txt"

                log_buffer = []
                text_buffer = []

                header = f"\n✅ New Packet #{self.validation_packet_count} received at {packet_time}\n"
                count_header = f"=== Packet Count: {self.validation_packet_count} ===\n"
                text_buffer.append(header)
                text_buffer.append(count_header)
                log_buffer.append(f"=== Packet Count: {self.validation_packet_count} ===\n")
                log_buffer.append(f"Packet #{self.validation_packet_count} received at {packet_time}\n")

                try:
                    for entry in server_data.get("result", []):
                        samples = (
                            entry['cvISOGenericCANProtobufData']
                            ['vehicleisogenericcanpayload']
                            ['genericcan']
                            ['sampledataisogenericList']
                        )
                        for sample in samples:
                            for item in sample['identifierdlcdataisogenericList']:
                                text_buffer.append("-" * 50 + "\n\n")
                                identifier = item['identifier']
                                dlc = item['dlc']
                                raw_hex_string = item['data']

                                try:
                                    identifier_int = int(identifier, 16)
                                    raw_bytes = bytes.fromhex(raw_hex_string)

                                    id_line = f"Identifier: 0x{identifier_int:X}\n"
                                    text_buffer.append(id_line)
                                    log_buffer.append("-" * 50)
                                    log_buffer.append(id_line.strip())

                                    if db:
                                        message = db.get_message_by_frame_id(identifier_int)
                                        decoded = message.decode(raw_bytes)

                                        for sig_name, value in decoded.items():
                                            line = f"    {sig_name}: {value:.2f}" if isinstance(value, (int, float)) else f"    {sig_name}: {value}"
                                            text_buffer.append(line + "\n")
                                            log_buffer.append(line)
                                except Exception as decode_err:
                                    err_msg = f"(Could not decode: {decode_err})"
                                    text_buffer.append(err_msg + "\n")
                                    log_buffer.append(err_msg)

                            text_buffer.append("\n")
                            log_buffer.append("")

                    file_exists = os.path.exists(file_name)
                    with open(file_name, "a", encoding="utf-8") as f:
                        if not file_exists:
                            f.write(f"Validation Log for VIN: {vin}\n")
                            f.write(f"Session started at: {self.start_datetime.strftime('%Y-%m-%d %H:%M:%S')}\n")
                            f.write("=" * 80 + "\n\n")
                        f.write("\n".join(log_buffer))
                        f.write("\n" + "=" * 80 + "\n")
                        f.write(f"Total packets received so far: {self.validation_packet_count}\n\n")

                except Exception as parse_err:
                    text_buffer.append("Waiting for API Response\n")
            else:
                text_buffer = [f"Same Packet (Last: #{self.validation_packet_count})\n"]

            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
            text_buffer.append(f"\nLast updated: {now}\n")

            self.validate_output.insert("1.0", "".join(text_buffer))

        except requests.exceptions.RequestException:
            self.validate_output.insert("1.0", "Waiting for API Response\n", 'error')


    def extract_server_value(self, server_data, can_id, signal_name):
        """
        Helper method to extract signal value from server response
        Modify this based on your actual API response structure
        """
        try:
            # Placeholder implementation - adapt to your API response format
            # This assumes server_data is a dictionary with messages containing signals
            messages = server_data.get('data', {}).get('messages', [])
            for msg in messages:
                if msg.get('can_id', 0) == can_id:
                    return msg.get('signals', {}).get(signal_name, 0)
            return 0
        except:
            return 0

    # def start_telemetry_refresh(self):
    #     """Start automatic telemetry data refresh"""
    #     if not self.vin_var.get().strip():
    #         messagebox.showerror("Error", "Please enter a VIN number")
    #         return
    #
    #     self.telemetry_refresh = True
    #     self.telemetry_start_btn.config(state=tk.DISABLED)
    #     self.telemetry_stop_btn.config(state=tk.NORMAL)

    # # Clear previous data and start fresh
    # self.telemetry_output.delete(1.0, tk.END)
    # self.telemetry_packet_count = 0
    # self.telemetry_count_label.config(text=f"Packets Received at Server: {self.telemetry_packet_count}")
    #
    # # Initialize last data tracking
    # self.last_telemetry_data = None
    # self.last_telemetry_timestamp = None

    # # Start the telemetry thread
    # self.telemetry_thread = threading.Thread(
    #     target=self.telemetry_refresh_loop,
    #     daemon=True
    # )
    # self.telemetry_thread.start()

    # def stop_telemetry_refresh(self):
    #     """Stop automatic telemetry data refresh"""
    #     self.telemetry_refresh = False
    #     self.telemetry_start_btn.config(state=tk.NORMAL)
    #     self.telemetry_stop_btn.config(state=tk.DISABLED)

    def telemetry_refresh_loop(self):
        CA_CERT = r"ca.pem"
        CLIENT_CERT = r"cc.pem"
        CLIENT_KEY = r"ck.pem"

        api_base = "https://aepltest.accoladeelectronics.com:8100/telemetryProtobuf/getTelemetryProtobufDataWithTLS"
        last_packet_hash = None

        while self.telemetry_refresh:
            try:
                vin = self.vin_var.get().strip()
                now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                if self.start_datetime:
                    start_date = self.start_datetime.strftime("%d/%m/%Y")
                    start_time = self.start_datetime.strftime("%I:%M:%S %p")
                else:
                    start_date = start_time = ""

                if self.end_datetime:
                    end_date = self.end_datetime.strftime("%d/%m/%Y")
                    end_time = self.end_datetime.strftime("%I:%M:%S %p")
                else:
                    end_date = end_time = ""

                query_params = {
                    "topic": f"/device/{vin}/MQTTPROTOBUF/telemetry",
                    "startDate": start_date,
                    "startTime": start_time,
                    "endDate": end_date,
                    "endTime": end_time
                }

                api_url = f"{api_base}?{urlencode(query_params)}"

                print(f"Requesting URL: {api_url}")  # Debug print

                response = requests.get(api_url, cert=(CLIENT_CERT, CLIENT_KEY), verify=False)
                response.raise_for_status()
                telemetry_data = response.json()

                current_packet_hash = hash(json.dumps(telemetry_data, sort_keys=True))

                if current_packet_hash != last_packet_hash:
                    self.telemetry_packet_count += 1
                    last_packet_hash = current_packet_hash
                    self.root.after(0, self.update_telemetry_display, telemetry_data, now, True)
                else:
                    self.root.after(0, self.update_telemetry_display, telemetry_data, now, False)

                time.sleep(API_REFRESH_INTERVAL)

            except requests.exceptions.RequestException as e:
                self.root.after(0, self.telemetry_output.insert, tk.END,
                                f"Waiting for API Response \n")
                time.sleep(API_REFRESH_INTERVAL)
            except Exception as e:
                self.root.after(0, self.telemetry_output.insert, tk.END,
                                f"Unexpected error: {e}\n", 'error')
                time.sleep(API_REFRESH_INTERVAL)

    def update_telemetry_display(self, telemetry_data, timestamp, is_new_packet):
        vin = self.vin_var.get().strip()
        date_str = datetime.now().strftime("%Y-%m-%d")
        file_name = f"received_telemetry_{vin}_{date_str}.txt"

        try:

            if is_new_packet:
                self.telemetry_count_label.config(
                    text=f"Packets Received at Server: {self.telemetry_packet_count}"
                )

                # Save to file with packet count tracking
                try:
                    file_exists = os.path.exists(file_name)
                    with open(file_name, "a", encoding="utf-8") as file:
                        # Write header for new files
                        if not file_exists:
                            file.write(f"TELEMETRY LOG FOR VIN: {vin}\n")
                            file.write(f"SESSION STARTED: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                            file.write("=" * 80 + "\n\n")

                        # Write packet header with count
                        file.write(f"=== PACKET #{self.telemetry_packet_count} ===\n")
                        file.write(f"Timestamp: {timestamp}\n")
                        file.write("-" * 50 + "\n")

                        for idx, item in enumerate(telemetry_data.get("result", [])):
                            file.write(f"\nItem {idx}\n")
                            file.write("\nBASIC INFORMATION\n" + "-" * 50 + "\n")

                            # Basic info
                            file.write(f"receivedAt           : {item.get('receivedAt', 'N/A')}\n")
                            file.write(f"telemetryProtobufTopic : {item.get('telemetryProtobufTopic', 'N/A')}\n")

                            # TLS Data
                            tls_data = item.get("telemetryProtobufWithTLSData", {})
                            file.write(f"messageId            : {tls_data.get('messageId', 'N/A')}\n")
                            file.write(f"to                   : {tls_data.get('to', 'N/A')}\n")
                            file.write(f"correlationId        : {tls_data.get('correlationId', 'N/A')}\n")
                            file.write(f"userId               : {tls_data.get('userId', 'N/A')}\n")
                            file.write(f"vehicleId            : {tls_data.get('vehicleId', 'N/A')}\n")
                            file.write(f"version              : {tls_data.get('version', 'N/A')}\n")
                            file.write(
                                f"timestamp (seconds)  : {tls_data.get('timeStamp', {}).get('seconds', 'N/A')}\n")
                            file.write(f"timestamp (nanos)    : {tls_data.get('timeStamp', {}).get('nanos', 'N/A')}\n")
                            file.write(f"type                 : {tls_data.get('type', 'N/A')}\n")
                            file.write(f"subtype              : {tls_data.get('subtype', 'N/A')}\n")
                            file.write(f"priority             : {tls_data.get('priority', 'N/A')}\n")
                            file.write(f"operatingState       : {tls_data.get('operatingState', 'N/A')}\n")
                            file.write(f"provisioningState    : {tls_data.get('provisioningState', 'N/A')}\n")

                            # Telemetry Payload
                            file.write("\n[Telemetry Payload]\n")
                            payload = tls_data.get("vehicletelemetrypayload", {})
                            measures_list = payload.get("measuresList", [])

                            for m_idx, measure in enumerate(measures_list):
                                file.write(f"\n  Measure {m_idx}\n")
                                for k, v in measure.items():
                                    file.write(f"    {k:<20}: {v}\n")

                        file.write("\n" + "=" * 80 + "\n")
                        file.write(f"END OF PACKET #{self.telemetry_packet_count}\n\n")

                except Exception as file_error:
                    print(f"Error writing to file: {file_error}")

            # Update the display
            self.telemetry_output.delete(1.0, tk.END)

            header = f"[{timestamp}] "
            header += f"NEW Packet #{self.telemetry_packet_count}\n" if is_new_packet else f"Same Packet (Last: #{self.telemetry_packet_count})\n"
            self.telemetry_output.insert("1.0", header, 'count')

            for idx, item in enumerate(telemetry_data.get("result", [])):
                self.telemetry_output.insert(tk.END, "-" * 50 + "\n")
                self.telemetry_output.insert(tk.END, f"\nItem {idx}\n", 'section')

                self.telemetry_output.insert(tk.END, "\nBASIC INFORMATION\n", 'subheader')
                self.telemetry_output.insert(tk.END, "-" * 50 + "\n")

                self.telemetry_output.insert(tk.END, f"receivedAt           : {item.get('receivedAt', 'N/A')}\n")
                self.telemetry_output.insert(tk.END,
                                             f"telemetryProtobufTopic : {item.get('telemetryProtobufTopic', 'N/A')}\n")

                tls_data = item.get("telemetryProtobufWithTLSData", {})
                self.telemetry_output.insert(tk.END, f"messageId            : {tls_data.get('messageId', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"to                   : {tls_data.get('to', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"correlationId        : {tls_data.get('correlationId', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"userId               : {tls_data.get('userId', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"vehicleId            : {tls_data.get('vehicleId', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"version              : {tls_data.get('version', 'N/A')}\n")
                self.telemetry_output.insert(tk.END,
                                             f"timestamp (seconds)  : {tls_data.get('timeStamp', {}).get('seconds', 'N/A')}\n")
                self.telemetry_output.insert(tk.END,
                                             f"timestamp (nanos)    : {tls_data.get('timeStamp', {}).get('nanos', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"type                 : {tls_data.get('type', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"subtype              : {tls_data.get('subtype', 'N/A')}\n")
                self.telemetry_output.insert(tk.END, f"priority             : {tls_data.get('priority', 'N/A')}\n")
                self.telemetry_output.insert(tk.END,
                                             f"operatingState       : {tls_data.get('operatingState', 'N/A')}\n")
                self.telemetry_output.insert(tk.END,
                                             f"provisioningState    : {tls_data.get('provisioningState', 'N/A')}\n")

                self.telemetry_output.insert(tk.END, "--------------------------------------------------\n")
                self.telemetry_output.insert(tk.END, "\n[Telemetry Payload]\n", 'heading')
                payload = tls_data.get("vehicletelemetrypayload", {})
                measures_list = payload.get("measuresList", [])

                for m_idx, measure in enumerate(measures_list):
                    self.telemetry_output.insert(tk.END, f"\n  Measure {m_idx}\n", 'subsection')
                    for k, v in measure.items():
                        self.telemetry_output.insert(tk.END, f"    {k:<20}: {v}\n")

            self.telemetry_output.insert(tk.END, "--------------------------------------------------\n\n")
            self.telemetry_output.see('1.0')

        except Exception as e:
            self.telemetry_output.delete('1.0', tk.END)
            self.telemetry_output.insert('1.0',
                                         "--------------------------------------------------\n"
                                         f"Error displaying telemetry: {e}\n"
                                         "--------------------------------------------------\n")

    def start_request_and_poll_thread(self):
        threading.Thread(target=self.request_and_poll_loop, daemon=True).start()




    def request_and_poll_loop(self):
        if self.busy:
            print("System already running in background")
            return

        self.busy = True
        self.no_response_count = 0
        self.change_confirm_count = 0

        try:
            interval = 10
            response_wait = 2.5

            while True:
                loop_start = time.monotonic()
                timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

                try:
                    sent_data = [0x00] * 8
                    request_msg = can.Message(
                        arbitration_id=0x150,
                        data=sent_data,
                        is_extended_id=False
                    )
                    if self.transmitter.send_message(request_msg):
                        print(f"[{timestamp}] Sent 0x150 request")
                        self.tx_count += 1
                        self.update_counters()
                    else:
                        print(f"[{timestamp}] Failed to send 0x150 request")

                except Exception as send_exc:
                    print(f"[Error] Failed to send request: {send_exc}")
                    self.busy = False
                    return

                response_msg = None
                recv_start = time.time()
                while time.time() - recv_start < response_wait:
                    temp_msg = self.transmitter.bus.recv(timeout=0.2)
                    if temp_msg and temp_msg.arbitration_id == 0x150:
                        if list(temp_msg.data) == sent_data:
                            print(f"[{timestamp}] Skipping echoed request frame")
                            continue
                        response_msg = temp_msg
                        break

                if response_msg:
                    raw_data = response_msg.data
                    print(
                        f"[{timestamp}] Received CAN Frame: ID=0x{response_msg.arbitration_id:X} Data={raw_data.hex().upper()}")

                    if raw_data != bytes([0x00] * 8):
                        self.current_data = raw_data
                        change_detected = False
                        if getattr(self, 'last_150_response', None) != self.current_data:
                            self.change_confirm_count += 1
                            if self.change_confirm_count >= 2:
                                self.last_150_response = self.current_data
                                self.change_confirm_count = 0
                                change_detected = True
                        else:
                            self.change_confirm_count = 0

                        self.IGN = self.current_data[0]
                        self.vtg = int.from_bytes(self.current_data[1:3], byteorder='big') / 1000
                        if self.IGN == 0:
                            self.stop_transmission()

                        output = [
                            f"[{timestamp}] New Data: {self.current_data.hex().upper()}",
                            f"[{timestamp}] Ignition: {self.IGN}",
                            f"[{timestamp}] Voltage: {self.vtg:.3f}"
                        ]

                        for line in output:
                            self.supervision_output.after(0, lambda l=line: self.supervision_output.insert(tk.END, l + "\n"))

                        self.log_to_excel(timestamp, self.current_data.hex().upper(), self.IGN, self.vtg)
                        self.no_response_count = 0
                    else:
                        print(f"[{timestamp}] Skipping all-zero frame")
                else:
                    print(f"[{timestamp}] No response received for 0x150")
                    self.no_response_count += 1

                if self.no_response_count >= 3:
                    print("Too many no-responses. Resetting CAN bus.")
                    try:
                        self.transmitter.bus.shutdown()
                        self.transmitter.bus = can.interface.Bus(channel='PCAN_USBBUS1', bustype='pcan')
                        self.no_response_count = 0
                    except Exception as reset_exc:
                        print(f"Error resetting CAN bus: {reset_exc}")

                elapsed = time.monotonic() - loop_start
                sleep_time = interval - elapsed
                if sleep_time > 0:
                    print(f"Sleeping for {sleep_time:.2f}s before next request.")
                    time.sleep(sleep_time)
                else:
                    print(
                        f"Warning: processing took longer ({elapsed:.2f}s) than interval {interval}s, skipping sleep.")

        finally:
            self.busy = False

    def log_to_excel(self, timestamp, frame_data, ignition, voltage):
        date_str = datetime.now().strftime('%Y-%m-%d')
        filename = f"Can_data_{date_str}.xlsx"

        file_exists = os.path.exists(filename)

        if file_exists:
            workbook = load_workbook(filename)
            sheet = workbook.active
        else:
            workbook = Workbook()
            sheet = workbook.active
            # Write header
            sheet.append(["Timestamp", "Supervision Frame", "Ignition", "Voltage"])

        # Append new row
        sheet.append([timestamp, frame_data, ignition, voltage])
        workbook.save(filename)

    def on_close(self):
        """Handle window close event"""
        global sending
        sending = False
        self.telemetry_refresh = False
        self.auto_validate = False

        if send_thread and send_thread.is_alive():
            send_thread.join(1.0)

        if self.telemetry_thread and self.telemetry_thread.is_alive():
            self.telemetry_thread.join(1.0)

        if self.validate_thread and self.validate_thread.is_alive():
            self.validate_thread.join(0.1)

        self.transmitter.shutdown()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = ModernUI(root)
    root.protocol("WM_DELETE_WINDOW", app.on_close)
    root.mainloop()