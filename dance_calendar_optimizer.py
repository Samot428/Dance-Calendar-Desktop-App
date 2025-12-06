import tkinter
import customtkinter
from tkinter import filedialog, messagebox
import reading_data
import pandas as pd
import numpy as np
from func import schedule_pairs, to_minutes
import os, shutil, re, sys
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

def resource_path(relative_path):
    """Return absolute path to resource, compatible with PyInstaller onefile/onedir."""
    try:
        base = sys._MEIPASS
    except AttributeError:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative_path)

customtkinter.set_default_color_theme("blue")
customtkinter.set_widget_scaling(1.0)
customtkinter.set_appearance_mode("System")

class App(customtkinter.CTk):
    def __init__(self):
        super().__init__()
        
        self.title("Dance Calendar Optimizer")
        self.geometry("1400x850")
        self.minsize(1200, 750)
        
        # Enhanced fonts
        self.font_title = customtkinter.CTkFont(size=28, weight="bold")
        self.font_section = customtkinter.CTkFont(size=16, weight="bold")
        self.font_body = customtkinter.CTkFont(size=13)
        self.font_button = customtkinter.CTkFont(size=14, weight="bold")
        
        # Configure main grid (2 rows: top row for couples/trainers, bottom for schedule)
        self.grid_columnconfigure(0, weight=1, minsize=350)  # sidebar
        self.grid_columnconfigure(1, weight=2, minsize=600)  # couples (smaller)
        self.grid_columnconfigure(2, weight=0, minsize=200)  # schedule (larger)
        self.grid_rowconfigure(0, weight=0)  # title
        self.grid_rowconfigure(1, weight=1)  # main content
        
        # ============= TITLE BAR =============
        title_frame = customtkinter.CTkFrame(self, height=80, corner_radius=0, fg_color=("gray85", "gray20"))
        title_frame.grid(row=0, column=0, columnspan=3, sticky="ew", padx=0, pady=0)
        title_frame.grid_columnconfigure(0, weight=1)
        
        title_label = customtkinter.CTkLabel(
            title_frame,
            text="🗓️ Dance Calendar Optimizer",
            font=self.font_title,
            text_color=("gray10", "gray90")
        )
        title_label.grid(row=0, column=0, pady=20)
        
        # ============= LEFT SIDEBAR (Controls & Settings) =============
        self.sidebar_frame = customtkinter.CTkScrollableFrame(
            self,
            width=200,
            corner_radius=0,
            fg_color=("gray90", "gray15")
        )
        self.sidebar_frame.grid(row=1, column=2, sticky="nsew", padx=0, pady=0)
        self.sidebar_frame.grid_columnconfigure(0, weight=1)
        
        # Section: Schedule Actions
        action_header = customtkinter.CTkLabel(
            self.sidebar_frame,
            text="⚙️ Actions",
            font=self.font_section,
            anchor="w"
        )
        action_header.grid(row=0, column=0, sticky="ew", padx=15, pady=(15, 5))
        
        self.load_excel_button = customtkinter.CTkButton(
            self.sidebar_frame,
            text="📂 Load Availability",
            command=self.load_excel_event,
            corner_radius=8,
            font=self.font_button,
            height=40
        )
        self.load_excel_button.grid(row=1, column=0, padx=15, pady=5, sticky="ew")
        
        self.done_button = customtkinter.CTkButton(
            self.sidebar_frame,
            text="✅ Generate Schedule",
            command=self.done_button_event,
            corner_radius=8,
            font=self.font_button,
            height=40,
            fg_color=("green", "darkgreen")
        )
        self.done_button.grid(row=2, column=0, padx=15, pady=5, sticky="ew")
        
        # Separator
        sep1 = customtkinter.CTkFrame(self.sidebar_frame, height=2, fg_color=("gray70", "gray30"))
        sep1.grid(row=3, column=0, sticky="ew", padx=15, pady=15)
        
        # Section: Appearance
        appear_header = customtkinter.CTkLabel(
            self.sidebar_frame,
            text="🎨 Appearance",
            font=self.font_section,
            anchor="w"
        )
        appear_header.grid(row=4, column=0, sticky="ew", padx=15, pady=(5, 5))
        
        self.appearance_mode_label = customtkinter.CTkLabel(
            self.sidebar_frame,
            text="Theme:",
            font=self.font_body,
            anchor="w"
        )
        self.appearance_mode_label.grid(row=5, column=0, sticky="w", padx=15, pady=(5, 0))
        
        self.appearance_mode_optionmenu = customtkinter.CTkOptionMenu(
            self.sidebar_frame,
            values=["Dark", "Light", "System"],
            command=self.change_appearance_mode_event,
            font=self.font_body
        )
        self.appearance_mode_optionmenu.set("System")
        self.appearance_mode_optionmenu.grid(row=6, column=0, padx=15, pady=(0, 10), sticky="ew")
        
        self.scaling_label = customtkinter.CTkLabel(
            self.sidebar_frame,
            text="UI Scale:",
            font=self.font_body,
            anchor="w"
        )
        self.scaling_label.grid(row=7, column=0, sticky="w", padx=15, pady=(5, 0))
        
        self.scaling_optionmenu = customtkinter.CTkOptionMenu(
            self.sidebar_frame,
            values=["80%", "90%", "100%", "110%", "120%"],
            command=self.scaling_event,
            font=self.font_body
        )
        self.scaling_optionmenu.set("100%")
        self.scaling_optionmenu.grid(row=8, column=0, padx=15, pady=(0, 10), sticky="ew")
        
        # Section: Help
        sep2 = customtkinter.CTkFrame(self.sidebar_frame, height=2, fg_color=("gray70", "gray30"))
        sep2.grid(row=9, column=0, sticky="ew", padx=15, pady=15)
        
        help_header = customtkinter.CTkLabel(
            self.sidebar_frame,
            text="❓ Help",
            font=self.font_section,
            anchor="w"
        )
        help_header.grid(row=10, column=0, sticky="ew", padx=15, pady=(5, 5))
        
        help_text = customtkinter.CTkTextbox(
            self.sidebar_frame,
            height=180,
            font=customtkinter.CTkFont(size=11),
            wrap="word",
            fg_color=("gray85", "gray25")
        )
        help_text.grid(row=11, column=0, padx=15, pady=(0, 15), sticky="ew")
        help_text.insert("1.0",
            "1. Add couples & durations in the 'Couples' tab\n\n"
            "2. Set up days, trainers, and time slots in the 'Schedule Setup' tab\n\n"
            "3. Load dancer availability from Excel (📂)\n\n"
            "4. Click 'Generate Schedule' (✅) to create optimal schedule\n\n"
            "5. Results auto-export to Excel & TXT files"
        )
        help_text.configure(state="disabled")
        
        # ============= MIDDLE COLUMN (Couples + Trainers stacked vertically) =============
        middle_container = customtkinter.CTkFrame(self, corner_radius=0, fg_color="transparent")
        middle_container.grid(row=1, column=0, sticky="nsew", padx=(10, 5), pady=10)
        middle_container.grid_columnconfigure(0, weight=1)
        middle_container.grid_rowconfigure(0, weight=2)  # couples section (60%)
        middle_container.grid_rowconfigure(1, weight=1)  # trainers section (40%)
        
        # --- COUPLES SECTION (top 60%) ---
        couples_container = customtkinter.CTkFrame(middle_container, corner_radius=8)
        couples_container.grid(row=0, column=0, sticky="nsew", padx=0, pady=(0, 5))
        couples_container.grid_columnconfigure(0, weight=1)
        couples_container.grid_rowconfigure(1, weight=1)
        
        # Header
        couples_header_frame = customtkinter.CTkFrame(couples_container, height=45, corner_radius=8, fg_color=("gray80", "gray25"))
        couples_header_frame.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 5))
        couples_header_frame.grid_columnconfigure(0, weight=1)
        
        couples_title = customtkinter.CTkLabel(
            couples_header_frame,
            text="👥 Couples & Groups",
            font=customtkinter.CTkFont(size=14, weight="bold"),
            anchor="w"
        )
        couples_title.grid(row=0, column=0, sticky="w", padx=12, pady=8)
        
        # Main couples frame
        self.main_frame = customtkinter.CTkFrame(couples_container, corner_radius=0, fg_color="transparent")
        self.main_frame.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(2, weight=1)
        
        # Compact input frame for couples
        self.entry_frame = customtkinter.CTkFrame(self.main_frame, fg_color="transparent")
        self.entry_frame.grid(row=0, column=0, sticky="ew", padx=0, pady=(0, 5))
        self.entry_frame.grid_columnconfigure(0, weight=3)
        self.entry_frame.grid_columnconfigure(1, weight=1)
        
        self.entry = customtkinter.CTkEntry(
            self.entry_frame,
            placeholder_text="Name a Name",
            font=customtkinter.CTkFont(size=12),
            height=32
        )
        self.entry.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.entry.bind("<Return>", lambda e: self.entry_button_event())
        
        self.entry_time = customtkinter.CTkEntry(
            self.entry_frame,
            placeholder_text="Min",
            font=customtkinter.CTkFont(size=12),
            width=60,
            height=32
        )
        self.entry_time.grid(row=0, column=1, sticky="ew", padx=(3, 0))
        self.entry_time.bind("<Return>", lambda e: self.entry_button_event())
        
        # Compact buttons
        self.button_frame = customtkinter.CTkFrame(self.main_frame, fg_color="transparent")
        self.button_frame.grid(row=1, column=0, sticky="ew", padx=0, pady=(0, 5))
        self.button_frame.grid_columnconfigure((0, 1), weight=1)
        
        self.entry_button = customtkinter.CTkButton(
            self.button_frame,
            text="➕ Add",
            command=self.entry_button_event,
            corner_radius=6,
            font=customtkinter.CTkFont(size=12, weight="bold"),
            height=32
        )
        self.entry_button.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        
        self.edit_button = customtkinter.CTkButton(
            self.button_frame,
            text="✏️ Edit",
            command=self.toggle_edit_mode,
            corner_radius=6,
            font=customtkinter.CTkFont(size=12, weight="bold"),
            fg_color="gray",
            height=32
        )
        self.edit_button.grid(row=0, column=1, sticky="ew", padx=(3, 0))
        
        # Group tabs
        self.couple_tabview = customtkinter.CTkTabview(self.main_frame, height=180)
        self.couple_tabview.grid(row=2, column=0, sticky="nsew", padx=0, pady=(0, 5))
        
        self.tab_textboxes = {}
        self.load_groups()
        
        # Compact group management
        self.add_group_frame = customtkinter.CTkFrame(self.main_frame, fg_color="transparent")
        self.add_group_frame.grid(row=3, column=0, sticky="ew", padx=0, pady=0)
        self.add_group_frame.grid_columnconfigure(0, weight=1)
        
        self.add_group_entry = customtkinter.CTkEntry(
            self.add_group_frame,
            placeholder_text="New Group",
            font=customtkinter.CTkFont(size=12),
            height=32
        )
        self.add_group_entry.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.add_group_entry.bind("<Return>", lambda e: self.add_group_event())
        
        add_grp_btn = customtkinter.CTkButton(
            self.add_group_frame,
            text="➕",
            command=self.add_group_event,
            width=50,
            height=32,
            corner_radius=6,
            font=customtkinter.CTkFont(size=16, weight="bold")
        )
        add_grp_btn.grid(row=0, column=1, padx=(3, 3))
        
        rem_grp_btn = customtkinter.CTkButton(
            self.add_group_frame,
            text="🗑️",
            command=self.remove_group_event,
            width=50,
            height=32,
            corner_radius=6,
            fg_color="red",
            hover_color="darkred",
            font=customtkinter.CTkFont(size=16, weight="bold")
        )
        rem_grp_btn.grid(row=0, column=2)
        
        # --- TRAINERS SECTION (bottom 40%) ---
        trainers_container = customtkinter.CTkFrame(middle_container, corner_radius=8)
        trainers_container.grid(row=1, column=0, sticky="nsew", padx=0, pady=(5, 0))
        trainers_container.grid_columnconfigure(0, weight=1)
        trainers_container.grid_rowconfigure(1, weight=1)
        
        # Trainers header
        trainers_header = customtkinter.CTkFrame(trainers_container, height=40, corner_radius=8, fg_color=("gray80", "gray25"))
        trainers_header.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 5))
        trainers_header.grid_columnconfigure(0, weight=1)
        
        trainers_title = customtkinter.CTkLabel(
            trainers_header,
            text="👨‍🏫 Trainers",
            font=customtkinter.CTkFont(size=14, weight="bold"),
            anchor="w"
        )
        trainers_title.grid(row=0, column=0, sticky="w", padx=12, pady=6)
        
        # Trainers scrollable frame
        self.trainers_frame = customtkinter.CTkScrollableFrame(
            trainers_container,
            fg_color="transparent"
        )
        self.trainers_frame.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))
        self.trainers_frame.grid_columnconfigure((0, 1), weight=1)
        
        self.trainers_frame_switches = []
        
        # Trainer input
        trainer_input_frame = customtkinter.CTkFrame(self.trainers_frame, fg_color="transparent")
        trainer_input_frame.grid(row=0, column=0, columnspan=2, sticky="ew", padx=0, pady=(0, 5))
        trainer_input_frame.grid_columnconfigure(0, weight=1)
        
        self.entry_trainers = customtkinter.CTkEntry(
            trainer_input_frame,
            placeholder_text="Trainer Name",
            font=customtkinter.CTkFont(size=12),
            height=32
        )
        self.entry_trainers.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.entry_trainers.bind("<Return>", lambda e: self.trainers_button_event())
        
        self.trainers_button = customtkinter.CTkButton(
            trainer_input_frame,
            text="➕",
            width=50,
            height=32,
            command=self.trainers_button_event,
            corner_radius=6,
            font=customtkinter.CTkFont(size=16, weight="bold")
        )
        self.trainers_button.grid(row=0, column=1)
        
        # ============= RIGHT SECTION (Schedule Setup - now with more space) =============
        schedule_container = customtkinter.CTkFrame(self, corner_radius=0)
        schedule_container.grid(row=1, column=1, sticky="nsew", padx=(5, 10), pady=10)
        schedule_container.grid_columnconfigure(0, weight=1)
        schedule_container.grid_rowconfigure(2, weight=1)
        
        # Header
        schedule_header_frame = customtkinter.CTkFrame(schedule_container, height=50, corner_radius=8, fg_color=("gray80", "gray25"))
        schedule_header_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 5))
        schedule_header_frame.grid_columnconfigure(0, weight=1)
        
        schedule_title = customtkinter.CTkLabel(
            schedule_header_frame,
            text="📅 Schedule Setup",
            font=self.font_section,
            anchor="w"
        )
        schedule_title.grid(row=0, column=0, sticky="w", padx=15, pady=10)
        
        # Day controls header
        day_controls = customtkinter.CTkFrame(schedule_container, fg_color="transparent")
        day_controls.grid(row=1, column=0, sticky="ew", padx=10, pady=5)
        day_controls.grid_columnconfigure(1, weight=1)
        
        day_label = customtkinter.CTkLabel(
            day_controls,
            text="🗓️ Days:",
            font=customtkinter.CTkFont(size=13, weight="bold")
        )
        day_label.grid(row=0, column=0, padx=10)
        
        self.minus_button = customtkinter.CTkButton(
            day_controls,
            text="➖",
            width=40,
            height=32,
            command=self.remove_day_event,
            corner_radius=8,
            font=customtkinter.CTkFont(size=16, weight="bold")
        )
        self.minus_button.grid(row=0, column=2, padx=5)
        
        self.plus_button = customtkinter.CTkButton(
            day_controls,
            text="➕",
            width=40,
            height=32,
            command=self.add_day_event,
            corner_radius=8,
            font=customtkinter.CTkFont(size=16, weight="bold")
        )
        self.plus_button.grid(row=0, column=3, padx=5)
        
        # Tabview container (now has full height)
        self.tabview_container = customtkinter.CTkFrame(schedule_container, corner_radius=8)
        self.tabview_container.grid(row=2, column=0, sticky="nsew", padx=10, pady=5)
        self.tabview_container.grid_columnconfigure(0, weight=1)
        self.tabview_container.grid_rowconfigure(0, weight=1)
        
        self.x = 1
        self.tab_time_widgets = {}
        self.tabview = None
        self.rebuild_tabview()
        
        self.edit_mode = False

    def load_groups(self):
        """Load existing groups from texty/skupiny directory."""
        try:
            groups_dir = resource_path("texty/skupiny")
            if not os.path.exists(groups_dir):
                os.makedirs(groups_dir)
            groups = os.listdir(groups_dir)
            for g in groups:
                self.add_group_tab(g, load_existing=True)
        except Exception as e:
            print(f"Error loading groups: {e}")

    def add_group_tab(self, group_name, load_existing=False):
        """Add a group tab to couple_tabview."""
        try:
            self.couple_tabview.add(group_name)
            parent = self.couple_tabview.tab(group_name)
            parent.grid_columnconfigure(0, weight=1)
            parent.grid_rowconfigure(0, weight=1)
            
            textbox = customtkinter.CTkTextbox(
                parent,
                height=200,
                font=self.font_body,
                wrap="word"
            )
            textbox.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
            textbox.tag_config("center", justify="center")
            
            self.tab_textboxes[group_name] = textbox
            
            if load_existing:
                couples_path = resource_path(f"texty/skupiny/{group_name}/couples_period.txt")
                if os.path.exists(couples_path):
                    with open(couples_path, "r", encoding="utf-8") as f:
                        content = f.read()
                        textbox.insert("1.0", content, "center")
        except Exception as e:
            messagebox.showwarning("Group", f"Group '{group_name}' may already exist: {e}")

    def rebuild_tabview(self):
        """Recreate day tabview."""
        existing_texts = self.get_all_tabs_texts()
        
        if self.tabview:
            try:
                self.tabview.destroy()
            except:
                pass
        
        # Create new tabview inside tabview_container
        self.tabview = customtkinter.CTkTabview(self.tabview_container)
        self.tabview.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)

        # Reset tab_textboxes for Day tabs only (preserve group tabs)
        day_tabs = {k: v for k, v in self.tab_textboxes.items() if not k.startswith("Day ")}
        self.tab_textboxes = day_tabs
        
        for i in range(1, self.x + 1):
            tab_name = f"Day {i}"
            self.tabview.add(tab_name)
            parent = self.tabview.tab(tab_name)
            parent.grid_columnconfigure(0, weight=1)
            parent.grid_rowconfigure(0, weight=0)  # trainer label
            parent.grid_rowconfigure(1, weight=1)  # trainer textbox (scrollable)
            parent.grid_rowconfigure(2, weight=0)  # lesson assignment frame
            parent.grid_rowconfigure(3, weight=0)  # time label
            parent.grid_rowconfigure(4, weight=0)  # time controls
            
            # Trainers textbox
            trainer_label = customtkinter.CTkLabel(
                parent,
                text="👨‍🏫 Assigned Trainers:",
                font=customtkinter.CTkFont(size=12, weight="bold"),
                anchor="w"
            )
            trainer_label.grid(row=0, column=0, sticky="w", padx=10, pady=(10, 5))
            
            textbox = customtkinter.CTkTextbox(parent, height=100, font=self.font_body)
            textbox.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)
            textbox.tag_config("center", justify="center")
            
            if tab_name in existing_texts:
                textbox.insert("1.0", existing_texts[tab_name], "center")
            
            self.tab_textboxes[tab_name] = textbox
            
            # --- LESSON ASSIGNMENT FRAME (per day) ---
            lesson_frame = customtkinter.CTkFrame(parent, fg_color=("gray90", "gray20"), corner_radius=6)
            lesson_frame.grid(row=2, column=0, sticky="ew", padx=10, pady=(5, 10))
            lesson_frame.grid_columnconfigure((0, 1), weight=1)
            
            lesson_label = customtkinter.CTkLabel(
                lesson_frame,
                text="📝 Assign Group Lesson:",
                font=customtkinter.CTkFont(size=11, weight="bold"),
                anchor="w"
            )
            lesson_label.grid(row=0, column=0, columnspan=2, sticky="w", padx=8, pady=(8, 5))
            
            # Trainer dropdown (will be populated when trainers are assigned)
            trainer_dropdown = customtkinter.CTkOptionMenu(
                lesson_frame,
                values=["Select Trainer"],
                font=customtkinter.CTkFont(size=11),
                height=30
            )
            trainer_dropdown.set("Select Trainer")
            trainer_dropdown.grid(row=1, column=0, sticky="ew", padx=(8, 4), pady=(0, 3))
            
            # Time entry
            time_entry = customtkinter.CTkEntry(
                lesson_frame,
                placeholder_text="14:00-15:30",
                font=customtkinter.CTkFont(size=11),
                height=30
            )
            time_entry.grid(row=1, column=1, sticky="ew", padx=(4, 8), pady=(0, 3))
            time_entry.bind("<Return>", lambda e, tn=tab_name: self.lesson_event(tn))
            
            # Assign button
            assign_btn = customtkinter.CTkButton(
                lesson_frame,
                text="✅ Assign Lesson",
                command=lambda tn=tab_name: self.lesson_event(tn),
                corner_radius=6,
                font=customtkinter.CTkFont(size=11, weight="bold"),
                height=32,
                fg_color=("blue", "darkblue")
            )
            assign_btn.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=(3, 8))
            
            # Store references per day tab for lesson assignment
            if not hasattr(self, 'tab_lesson_widgets'):
                self.tab_lesson_widgets = {}
            self.tab_lesson_widgets[tab_name] = {
                'dropdown': trainer_dropdown,
                'time_entry': time_entry
            }
            
            # Time frame
            time_label = customtkinter.CTkLabel(
                parent,
                text="⏰ Time Window:",
                font=customtkinter.CTkFont(size=12, weight="bold"),
                anchor="w"
            )
            time_label.grid(row=3, column=0, sticky="w", padx=10, pady=(10, 5))
            
            time_frame = customtkinter.CTkFrame(parent, fg_color="transparent")
            time_frame.grid(row=4, column=0, sticky="ew", padx=10, pady=(0, 10))
            time_frame.grid_columnconfigure((0, 1), weight=1)
            
            # Start column
            start_frame = self.create_time_control(time_frame, "Start Time", "08:00", "start", tab_name)
            start_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
            
            # End column
            end_frame = self.create_time_control(time_frame, "End Time", "21:00", "end", tab_name)
            end_frame.grid(row=0, column=1, sticky="nsew", padx=(5, 0))

    def create_time_control(self, parent, label_text, placeholder, entry_type, tab_name):
        """Create a time control widget with label, entry, and +/- buttons."""
        frame = customtkinter.CTkFrame(parent, corner_radius=8, fg_color=("gray85", "gray20"))
        frame.grid_columnconfigure(0, weight=1)
        
        label = customtkinter.CTkLabel(
            frame,
            text=label_text,
            font=customtkinter.CTkFont(size=12, weight="bold")
        )
        label.grid(row=0, column=0, columnspan=2, pady=(8, 5))
        
        entry = customtkinter.CTkEntry(
            frame,
            placeholder_text=placeholder,
            justify="center",
            font=customtkinter.CTkFont(size=14),
            height=36
        )
        entry.grid(row=1, column=0, columnspan=2, padx=10, pady=5, sticky="ew")
        
        btn_frame = customtkinter.CTkFrame(frame, fg_color="transparent")
        btn_frame.grid(row=2, column=0, columnspan=2, pady=(0, 8))
        
        up_btn = customtkinter.CTkButton(
            btn_frame,
            text="▲",
            width=50,
            height=28,
            command=lambda: self.add_time_event(entry_type),
            corner_radius=6
        )
        up_btn.grid(row=0, column=0, padx=2)
        
        down_btn = customtkinter.CTkButton(
            btn_frame,
            text="▼",
            width=50,
            height=28,
            command=lambda: self.subtract_time_event(entry_type),
            corner_radius=6
        )
        down_btn.grid(row=0, column=1, padx=2)
        
        if tab_name not in self.tab_time_widgets:
            self.tab_time_widgets[tab_name] = {}
        self.tab_time_widgets[tab_name][entry_type] = entry
        
        return frame

    def toggle_edit_mode(self):
        """Toggle edit mode for couple textboxes."""
        current_tab = self.couple_tabview.get()
        textbox = self.tab_textboxes.get(current_tab)
        if not textbox:
            messagebox.showerror("Error", "No textbox for current tab.")
            return
        
        self.edit_mode = not self.edit_mode
        
        if self.edit_mode:
            textbox.configure(state="normal")
            self.edit_button.configure(fg_color="orange", text="💾 Save")
            messagebox.showinfo("Edit Mode", f"Edit mode ON for '{current_tab}'.\nClick Save when done.")
        else:
            self.save_textbox_changes(current_tab, textbox)
            textbox.configure(state="normal")
            self.edit_button.configure(fg_color="gray", text="✏️ Edit")
            messagebox.showinfo("Saved", f"Changes saved for '{current_tab}'.")

    def save_textbox_changes(self, tab_name, textbox):
        """Save textbox contents back to the couples_period.txt file and couples.txt file."""
        try:
            content = textbox.get("1.0", "end-1c")
            lines = [ln.strip() for ln in content.splitlines() if ln.strip()]

            path = resource_path(f"texty/skupiny/{tab_name}/couples_period.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))

            couples_path = resource_path(f"texty/skupiny/{tab_name}/couples.txt")
            couple_names = []
            for line in lines:
                parts = line.rsplit(" ", 1)
                if len(parts) == 2 and re.fullmatch(r"\d+", parts[1]):
                    couple_names.append(parts[0])
                else:
                    couple_names.append(line)
            with open(couples_path, "w", encoding="utf-8") as f:
                f.write("\n".join(couple_names) if couple_names else "")
        except Exception as e:
            messagebox.showerrorr("Save Error", f"Failed to save changes: {e}")

    def _safe_remove_tab(self, tabview, name):
        """Remove tab in a way compatible with different CTkTabview versions."""
        if not tabview or not name:
            return
        try:
            if hasattr(tabview, "remove"):
                tabview.remove(name)
            elif hasattr(tabview, "delete"):
                tabview.delete(name)
            else:
                if hasattr(tabview,"_tabs"):
                    tabview._tabs.pop(name, None)
        except Exception as e:
            raise RuntimeError(f"Failed to remove the tab '{name}': {e}")
    def remove_group_event(self):
        """Removes a group out of the database"""
        group = self.add_group_entry.get()
        if not group:
            messagebox.showerror("No Couple", "You have to insert a Couple")
            return
        
        if not messagebox.askyesno("Confirm delete", f"Delete group '{group}' and its data?"):
            return
        group_dir = resource_path(os.path.join("texty", "skupiny", group))
        try:
            if os.path.isdir(group_dir):
                shutil.rmtree(group_dir)
        except Exception as e:
            messagebox.showwarning("Warning", f"Failed to remove data for '{group}': {e}")
        try:
            self._safe_remove_tab(self.couple_tabview, group)
        except Exception as e:
            messagebox.showwarning("Warning", f"Could not remove tab '{group}': {e}")
        
        try:
            remaining = list(self.couple_tabview._tabs.keys()) if hasattr(self.couple_tabview, "_tabs") else []
            if remaining:
                try:
                    self.couple_tabview.set(remaining[0])
                except Exception:
                    pass
        except Exception:
            pass

        messagebox.showinfo("Removed", f"Group '{group}' removed.")
        
        self.add_group_entry.delete(0, "end")
        self.add_group_entry.focus()
    def add_group_event(self):
        """Add a new group to the couple_tabview so the pairs can be in different groups"""
        group = self.add_group_entry.get().strip()
        if not group:
            messagebox.showerror("Error", "Group name cannot be empty.")
            return
        
        # create group directory if needed
        group_dir = resource_path(f"texty/skupiny/{group}")
        os.makedirs(group_dir, exist_ok=True)
        try:
            self.couple_tabview.add(group)
            parent = self.couple_tabview.tab(group)
            parent.grid_columnconfigure(0, weight=1)
            parent.grid_rowconfigure(0, weight=1)
            textbox = customtkinter.CTkTextbox(parent, height=140, width=240)
            textbox.grid(row=0, column=0, sticky="nsew", padx=8, pady=(0,10))
            textbox.tag_config("center", justify="center")
        except Exception as e:
            messagebox.showinfo("Group Entry", "This group already exists")
        # Store textbox in tab_textboxes so entry_button_event can find it
        self.tab_textboxes[group] = textbox
        
        # Load existing couples from group file
        try:
            with open(resource_path(f"{group_dir}/couples_period.txt"), "r", encoding="utf-8") as f:
                lines = f.readlines()
                for line in lines:
                    textbox.insert("end", line, "center")
        except Exception:
            # Create empty file if it doesn't exist
            with open(resource_path(f"{group_dir}/couples_period.txt"), "w", encoding="utf-8") as f:
                f.write("")
            with open(resource_path(f"{group_dir}/couples.txt"), "w", encoding="utf-8") as f:
                f.write("")
        self.add_group_entry.delete(0, "end")
        self.add_group_entry.focus()
    
    def entry_button_event(self):
        """Add or update a couple + duration in couples.txt and refresh the UI."""
        couple_text = self.entry.get().strip()
        current_tab = self.couple_tabview.get()

        if not couple_text:
            return

        # duration/period (minutes)
        period = self.entry_time.get().strip() or "60"
        if not re.fullmatch(r"\d+", period):
            messagebox.showerror("Error", "Period must be a number of minutes.")
            return

        # parse couple names (accept "a", "and", comma, dash)
        parts = re.split(r'\s+a\s+|\s+and\s+|,|\s*-\s*', couple_text, maxsplit=1, flags=re.IGNORECASE)
        if len(parts) < 2:
            messagebox.showerror("Error", "Couple must be in format 'Name a Name' (or 'Name and Name').")
            return
        left = parts[0].strip()
        right = parts[1].strip()
        pair_key = f"{left} a {right}"
        new_line = f"{pair_key} {period}"

        path = resource_path(f"texty/skupiny/{current_tab}/couples_period.txt")
        lines = []
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as fh:
                lines = [ln.rstrip("\n") for ln in fh.readlines()]

        def norm_pair(line_or_pair):
            # remove trailing numeric duration if present, normalize separators/spaces and lowercase
            s = str(line_or_pair).rstrip()
            toks = s.rsplit(" ", 1)
            if len(toks) == 2 and re.fullmatch(r"\d+", toks[1]):
                names = toks[0]
            else:
                names = s
            parts2 = re.split(r'\s+a\s+|\s+and\s+|,|\s*-\s*', names, maxsplit=1, flags=re.IGNORECASE)
            if len(parts2) >= 2:
                normalized = f"{parts2[0].strip()} a {parts2[1].strip()}"
            else:
                normalized = re.sub(r'\s+', ' ', names).strip()
            return normalized.lower()

        target_norm = norm_pair(pair_key)
        found = False
        for idx, ln in enumerate(lines):
            if norm_pair(ln) == target_norm:
                lines[idx] = new_line
                found = True
                break

        if not found:
            # append new line
            lines.append(new_line)

        with open(resource_path(f"texty/skupiny/{current_tab}/couples.txt"), "r", encoding="utf-8") as f:
            ls = f.readlines()
            if f"{couple_text}\n" in ls or couple_text in ls:
                pass
            else:
                with open(resource_path(f"texty/skupiny/{current_tab}/couples.txt"), "a", encoding="utf-8") as file:
                    file.write("\n")
                    file.write(couple_text)

        # write back file (ensure trailing newline)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines).rstrip() + "\n")

        # refresh textbox contents
        textbox = self.tab_textboxes.get(current_tab)
        if textbox:
            textbox.delete("0.0", "end")
        for ln in lines:
            textbox.insert("end", ln + "\n", "center")
        self.adjust_text_box_height()

        # clear inputs and focus
        self.entry.delete(0, "end")
        self.entry_time.delete(0, "end")
        self.entry.focus()

        messagebox.showinfo("Saved", f"{'Updated' if found else 'Added'}: {pair_key} ({period} min)")
    def days_button_event(self):
        # initialize number of days and replace the entry/button with a tabview
        self.x = int(self.entry_days.get())
        self.days_button.destroy()
        self.entry_days.destroy()

        # frame that will hold left button, tabview, right button
        self.tabview_frame = customtkinter.CTkFrame(self)
        self.tabview_frame.grid(row=self.ROW, column=2, padx=20, pady=20, sticky="nsew", columnspan=2)
        self.tabview_frame.grid_columnconfigure((0,1,2), weight=1)
        self.tabview_frame.grid_rowconfigure((0,2), weight=0)
        self.tabview_frame.grid_rowconfigure(1, weight=1)

        # left (minus) button
        self.minus_button = customtkinter.CTkButton(self.tabview_frame, text="-", width=30, command=self.remove_day_event)
        self.minus_button.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)

        # placeholder for tabview (created by rebuild_tabview)
        self.tabview = None

        # right (plus) button
        self.plus_button = customtkinter.CTkButton(self.tabview_frame, text="+", width=30, command=self.add_day_event)
        self.plus_button.grid(row=0, column=2, sticky="nsew", padx=5, pady=5)

        # build the initial tabview
        self.rebuild_tabview()
    
    def adjust_text_box_height(self):
        """Adjust height of current tab's textbox based on line count."""
        current_tab = self.couple_tabview.get()
        textbox = self.tab_textboxes.get(current_tab)
        if not textbox:
            return
        num_lines = int(textbox.index('end-1c').split('.')[0])
        min_height = 50
        max_height = 400
        line_height = 20
        new_height = min(max(num_lines * line_height, min_height), max_height)
        textbox.configure(height=new_height)

    def lesson_event(self, tab_name=None):
        """Assign a group lesson to a trainer for the specified day tab."""
        if tab_name is None:
            tab_name = self.tabview.get()
        
        # Get lesson widgets for this specific day
        if not hasattr(self, 'tab_lesson_widgets') or tab_name not in self.tab_lesson_widgets:
            messagebox.showerror("Error", "Lesson controls not found for this day")
            return
        
        lesson_widgets = self.tab_lesson_widgets[tab_name]
        current_trainer = lesson_widgets['dropdown'].get()
        
        if current_trainer == "Select Trainer" or not current_trainer:
            messagebox.showwarning("No Trainer", "Please select a trainer first")
            return
        
        time = lesson_widgets['time_entry'].get().split("-")
        if len(time) != 2:
            messagebox.showerror("Invalid Format", "Time must be in format HH:MM-HH:MM (e.g. 14:00-15:30)")
            return
        
        def valid_time(t):
            try:
                t = t.strip()
                datetime.strptime(t, "%H:%M")
                return True
            except ValueError:
                return False
        
        if valid_time(time[0]) and valid_time(time[1]):
            tabbox = self.tab_textboxes.get(tab_name)
            if not tabbox:
                messagebox.showerror("Error", "No day tab selected")
                return
            text = tabbox.get("0.0","end")
            trainers= []
            trainer = []
            for t in text:
                if t != "\n":
                    trainer.append(t)
                    continue
                trainers.append("".join(trainer))
                trainer = []
            tabbox.delete("0.0", "end")
            for t in trainers:
                tabbox.tag_config("center", justify="center")
                if t == current_trainer:
                    tabbox.insert("end", f"{t} {time[0].strip()}-{time[1].strip()}\n", "center")
                    continue
                tabbox.insert("end", f"{t}" + "\n", "center")
            lesson_widgets['time_entry'].delete(0, "end")
            messagebox.showinfo("Success", f"Lesson assigned to {current_trainer}")
            return
        messagebox.showerror("Invalid Time", "Times must be in HH:MM format (e.g. 14:00)")
        return

    def trainers_button_event(self):
        name = self.entry_trainers.get()
        self.entry_trainers.delete(0, "end")
        self.entry_trainers.focus()
        if not self.trainers_frame_switches:
            self.add_button = customtkinter.CTkButton(
                self.trainers_frame,
                text="Add",
                command=self.add_button_event,
                )
            self.add_button.grid(row=1, columnspan=2, pady=(10,0))
        if name:
            trainer = customtkinter.CTkSwitch(
                master=self.trainers_frame,
                text=name
                )
            # Place switches after lesson frame (row 2+)
            trainer.grid(row=len(self.trainers_frame_switches)+2, column=0, padx=10, pady=(10,0), sticky="w")
            
            # Add right-click context menu for editing/deleting
            trainer.bind("<Button-3>", lambda e, t=trainer: self.show_trainer_context_menu(e, t))
            
            self.trainers_frame_switches.append(trainer)
            
            # Update trainer dropdown with new trainer
            current_trainers = [t.cget("text") for t in self.trainers_frame_switches]
            #self.trainer_lesson.configure(values=current_trainers if current_trainers else ["Select Trainer"])

    def show_trainer_context_menu(self, event, trainer_switch):
        """Show context menu for trainer switch (right-click)."""
        menu = tkinter.Menu(self, tearoff=0)
        menu.add_command(
            label="✏️ Rename",
            command=lambda: self.rename_trainer(trainer_switch)
        )
        menu.add_command(
            label="🗑️ Delete",
            command=lambda: self.delete_trainer(trainer_switch)
        )
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def rename_trainer(self, trainer_switch):
        """Rename a trainer via dialog."""
        old_name = trainer_switch.cget("text")
        
        # Create simple input dialog
        dialog = customtkinter.CTkInputDialog(
            text=f"Rename '{old_name}' to:",
           title="Rename Trainer"
        )
        new_name = dialog.get_input()
        
        if not new_name or new_name.strip() == "":
            return
        
        new_name = new_name.strip()
        
        # Check if new name already exists
        existing_names = [t.cget("text") for t in self.trainers_frame_switches]
        if new_name in existing_names:
            messagebox.showerror("Error", f"Trainer '{new_name}' already exists")
            return
        
        # Update the switch text
        trainer_switch.configure(text=new_name)
        
        # Update any day tabs where this trainer was assigned
        for tab_name, textbox in self.tab_textboxes.items():
            if not tab_name.startswith("Day "):
                continue
            
            content = textbox.get("1.0", "end-1c")
            # Replace old name with new name in the textbox
            updated_content = content.replace(old_name, new_name)
            if updated_content != content:
                textbox.delete("1.0", "end")
                textbox.insert("1.0", updated_content)
                
                # Update dropdown if this tab has lesson widgets
                if hasattr(self, 'tab_lesson_widgets') and tab_name in self.tab_lesson_widgets:
                    lesson_widgets = self.tab_lesson_widgets[tab_name]
                    current_trainers = [line.split()[0] for line in updated_content.split("\n") if line.strip()]
                    lesson_widgets['dropdown'].configure(values=current_trainers if current_trainers else ["Select Trainer"])
                    
                    # Update selected trainer if it was the renamed one
                    if lesson_widgets['dropdown'].get() == old_name:
                        lesson_widgets['dropdown'].set(new_name)
        
        messagebox.showinfo("Success", f"Renamed '{old_name}' to '{new_name}'")

    def delete_trainer(self, trainer_switch):
        """Delete a trainer from the list."""
        trainer_name = trainer_switch.cget("text")
        
        # Confirm deletion
        if not messagebox.askyesno("Confirm Delete", f"Delete trainer '{trainer_name}'?"):
            return
        
        # Check if trainer is assigned to any day
        assigned_days = []
        for tab_name, textbox in self.tab_textboxes.items():
            if not tab_name.startswith("Day "):
                continue
            content = textbox.get("1.0", "end-1c")
            if trainer_name in content:
                assigned_days.append(tab_name)
        
        if assigned_days:
            msg = f"Trainer '{trainer_name}' is assigned to:\n" + "\n".join(assigned_days)
            msg += "\n\nDelete anyway? (will be removed from all days)"
            if not messagebox.askyesno("Trainer Assigned", msg):
                return
            
            # Remove from all day tabs
            for tab_name in assigned_days:
                textbox = self.tab_textboxes[tab_name]
                lines = textbox.get("1.0", "end-1c").split("\n")
                # Remove lines containing this trainer
                filtered_lines = [line for line in lines if not line.startswith(trainer_name)]
                textbox.delete("1.0", "end")
                textbox.insert("1.0", "\n".join(filtered_lines))
                
                # Update dropdown
                if hasattr(self, 'tab_lesson_widgets') and tab_name in self.tab_lesson_widgets:
                    lesson_widgets = self.tab_lesson_widgets[tab_name]
                    remaining = [line.split()[0] for line in filtered_lines if line.strip()]
                    lesson_widgets['dropdown'].configure(values=remaining if remaining else ["Select Trainer"])
                    if lesson_widgets['dropdown'].get() == trainer_name:
                        lesson_widgets['dropdown'].set("Select Trainer")
        
        # Remove switch from list and destroy widget
        self.trainers_frame_switches.remove(trainer_switch)
        trainer_switch.destroy()
        
        # Reposition remaining switches
        for idx, switch in enumerate(self.trainers_frame_switches):
            switch.grid(row=idx+2, column=0, padx=10, pady=(10,0), sticky="w")
        
        messagebox.showinfo("Deleted", f"Trainer '{trainer_name}' removed")


    def add_button_event(self):
        try:
            current_tab = self.tabview.get()
            textbox = self.tab_textboxes.get(current_tab)
            if not textbox:
                messagebox.showwarning("No day selected", "No textbox available for the current day. Make sure a day tab exists.")
                return
            

            # Get existing trainers with their lesson times (if any)
            existing_text = textbox.get("1.0", "end-1c")
            existing_trainers = {}

            for line in existing_text.split("\n"):
                line = line.strip()
                if not line:
                    continue

                # Extract trainer name (first word/words before time pattern or end of line)
                trainer_name = line.split()[0] if line else ""
                if trainer_name:
                    existing_trainers[trainer_name] = line
            
            # Get currently selected trainers from switches
            selected_trainers = []
            for t in self.trainers_frame_switches:
                if t.get():
                    selected_trainers.append(t.cget("text"))
            
            # Build new content: preserve existing lines, add new trainers
            new_lines = []
            for trainer_name in selected_trainers:
                if trainer_name in existing_trainers:
                    # Keep existing line (preserves lesson times)
                    new_lines.append(existing_trainers[trainer_name])
                else:
                    # New trainer (no lesson time yet)
                    new_lines.append(trainer_name)
            
            # Update textbox
            textbox.delete("1.0", "end")
            textbox.tag_config("center", justify="center")
            for line in new_lines:
                textbox.insert("end", line + "\n", "center")
            
            # Extract trainer names for dropdown (without times)
            trainers = [line.split()[0] for line in new_lines if line.strip()]

            # Update lesson dropdown for this day tab
            if trainers and hasattr(self, 'tab_lesson_widgets'):
                lesson_widgets = self.tab_lesson_widgets.get(current_tab)
                if lesson_widgets:
                    lesson_widgets['dropdown'].configure(values=trainers)
                    if lesson_widgets['dropdown'].get() == "Select Trainer":
                        lesson_widgets['dropdown'].set(trainers[0])

        except Exception as e:
            print("Error in add_button_event:", e)

    def load_excel_event(self):
        """Open file dialog, read excel using reading_data.py and build dancer map"""
        current_day = self.tabview.get()
        path = filedialog.askopenfilename(title="Select Excel File", filetypes=[("Excel files", "*.xlsx;*.xls")])
        if not path:
            return
        df, mask = reading_data.read_excel_to_df(path=path, sheet=current_day)
        dancers_availability, times = reading_data.build_dancer_dict(mask=mask, df=df, as_pairs=True)
        self.dancers_availability = dancers_availability
        self.loaded_df = df
        self.loaded_mask = mask

        # handlin time_counter
        self.time_counter = dict(zip(times, [0]*len(times)))
        self.couples_availability = {}
        # current_group = self.couple_tabview.get()
        skupiny_path = resource_path("texty/skupiny")
        for s in os.listdir(skupiny_path):
            couples_file = resource_path(os.path.join("texty", "skupiny", s, "couples.txt"))
            with open(couples_file, "r", encoding="utf-8") as f:
                lines = f.readlines()
            # text = self.text_box.get("0.0", "end")
            # lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            couples = []
            try:
                for line in lines:
                    #"Name a Name" (case-insensitive)
                    parts = re.split(r'\s+a\s+', line, maxsplit=1, flags=re.IGNORECASE)
                    if len(parts) == 2:
                        couples.append((parts[0].strip(), parts[1].strip()))
                    else:
                        # fallback: try common separators like comma, slash or dash
                        parts = re.split(r'\s*[,/\\\-]\s*', line, maxsplit=1)
                        if len(parts) == 2:
                            couples.append((parts[0].strip(), parts[1].strip()))
                # `couples` is now a list of 2-tuples like [("Chlapec","Dievča"), ...]
                for c in couples:
                    time = reading_data.couple_time(couple=c, dancers_availability=dancers_availability, time_counter=self.time_counter)
                    self.couples_availability[f"{c[0]} a {c[1]}"] = time
                    
                # small feedback: number of dancers and rows
                num_dancers = len(dancers_availability)
                num_slots = len(next(iter(dancers_availability.values()))) if num_dancers > 0 else 0
                
                messagebox.showinfo("Loaded", f"Loaded {path}\nDancers: {num_dancers}\nSlots: {num_slots}")
            
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load Excel: \n{e}")
        
    #Appearance mode and scaling functions
    def change_appearance_mode_event(self, new_appearance_mode:str):
        customtkinter.set_appearance_mode(new_appearance_mode)
    def scaling_event(self, new_scaling:str):
        new_scaling_float = int(new_scaling.replace("%", "")) / 100
        customtkinter.set_widget_scaling(new_scaling_float)
    
    def done_button_event(self):
        """Schedule pairs across days using solver."""
        print(self.couples_availability)
        if not hasattr(self, 'couples_availability') or not self.couples_availability:
            messagebox.showerror("Error", "No couples loaded. Use 'Load Excel' first.")
            return
        
        days = self.get_all_tabs_texts()
        available_times= 0
        for i in range(1, self.x+1):
            treneri = days[f"Day {i}"]
            for t in treneri.split("\n"):
                available_times += 1 if t != "" else 0
        #print(available_times)
        current_group = self.couple_tabview.get()
        
        # Read durations from current group's couples_period.txt
        durations = {}
        try:
            skupiny = os.listdir(resource_path("texty/skupiny"))
            
            for s in skupiny:
                period_file = resource_path(os.path.join("texty", "skupiny", s, "couples_period.txt"))
                with open(period_file, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if not line:
                            continue
                        parts = line.rsplit(" ", 1)
                        if len(parts) == 2 and parts[1].isdigit():
                            couple = parts[0]
                            durations[couple] = int(parts[1])
        except Exception as e:
            messagebox.showwarning("Warning", f"Could not read durations: {e}")
        
        # compute number of slots per base window (N) and build unavailable_slots set
        unavailable_slots = set()
        try:
            sample = next(iter(self.couples_availability.values()))
            times_list = list(sample.keys())
            N = len(times_list)
            # compute slot length estimate and slot end mapping
            times_minutes = [to_minutes(t.split()[0]) for t in times_list]
            slot_len = (times_minutes[1] - times_minutes[0]) if len(times_minutes) > 1 else 30
        except Exception:
            N = 0
            times_minutes = []
            slot_len = 30

        # gather occupied slots per day by parsing lesson intervals from day textboxes
        for day_idx in range(1, self.x + 1):
            tab = f"Day {day_idx}"
            tb = self.tab_textboxes.get(tab)
            if not tb or N == 0:
                continue
            text = tb.get("1.0", "end").splitlines()
            for line in text:
                m = re.search(r'(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})', line)
                if not m:
                    continue
                s_min = to_minutes(m.group(1))
                e_min = to_minutes(m.group(2))
                # mark slots in this day's base window that overlap [s_min, e_min)
                for slot_idx, sm in enumerate(times_minutes):
                    slot_start = sm
                    slot_end = times_minutes[slot_idx+1] if slot_idx+1 < len(times_minutes) else (sm + slot_len)
                    if not (slot_end <= s_min or slot_start >= e_min):
                        global_idx = (day_idx - 1) * N + slot_idx
                        unavailable_slots.add(global_idx)

        try:
            result = schedule_pairs(data=self.couples_availability, durations=durations, windows=available_times, unavailable_slots=unavailable_slots, max_solutions=5)
            
            if result[1] is not None:  # error
                messagebox.showerror("Scheduling error", "No feasible schedule found.\n Sorry, but you have to omit some pairs in the excel file.\nTry always to remove just one pair, because only one pair can cause 'the problem with no available schedule'")
                return
            
            solutions = result[0]  # list of solutions
            if not solutions:
                messagebox.showinfo("Result", "No feasible schedule found.\n Sorry, but you have to omit some pairs in the excel file.\nTry always to remove just one pair, because only one pair can cause 'the problem with no available schedule'")
                return

            # --- SORT SOLUTIONS & PAIRS CHRONOLOGICALLY ---
            sorted_solutions = self.sort_solutions(solutions)

            # display all solutions
            lines = [f"Found {len(sorted_solutions)} solution(s):\n"]
            for sol_idx, sol in enumerate(sorted_solutions, 1):
                lines.append(f"\n--- Solution {sol_idx} ---")
                for pair, info in sol.items():   # already sorted by start_index
                    start = info.get("start", "?")
                    end = info.get("end", "?")
                    lines.append(f"{pair}: {start} – {end}")
            
            output_text = "\n".join(lines)
            messagebox.showinfo("Schedule", output_text[:2000] + ("..." if len(output_text) > 2000 else ""))
            for s in sorted_solutions:
                print(s)
            # Export schedules to files
            self.export_schedule_to_excel(sorted_solutions)
            self.export_schedule_to_txt(sorted_solutions)

        except Exception as e:
            messagebox.showerror("Scheduling error", str(e))
    def export_schedule_to_excel(self, solutions):
        """Export all solutions to an Excel file."""
        try:
            filename = f"schedule_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            wb = openpyxl.Workbook()
            wb.remove(wb.active)  # remove default sheet

            for sol_idx, sol in enumerate(solutions, 1):
                ws = wb.create_sheet(f"Solution {sol_idx}")
                # header
                ws['A1'] = "Couple"
                ws['B1'] = "Start"
                ws['C1'] = "End"
                ws['D1'] = "Window"
                
                header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                header_font = Font(bold=True, color="FFFFFF")
                for cell in ['A1', 'B1', 'C1', 'D1']:
                    ws[cell].fill = header_fill
                    ws[cell].font = header_font
                    ws[cell].alignment = Alignment(horizontal="center", vertical="center")

                # data rows (iterate in chronological order -> solutions already sorted)
                row = 2
                for pair, info in sol.items():
                    ws[f'A{row}'] = pair
                    ws[f'B{row}'] = info.get("start", "?")
                    ws[f'C{row}'] = info.get("end", "?")
                    ws[f'D{row}'] = info.get("window", "?")
                    row += 1

                # auto-fit columns
                ws.column_dimensions['A'].width = 25
                ws.column_dimensions['B'].width = 20
                ws.column_dimensions['C'].width = 20
                ws.column_dimensions['D'].width = 10

            wb.save(filename)
            messagebox.showinfo("Export", f"Schedule exported to {filename}")
            print(f"Schedule saved to {filename}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export Excel: {e}")

    def export_schedule_to_txt(self, solutions):
        """Export all solutions to a text file."""
        try:
            filename = f"schedule_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
            with open(filename, "w", encoding="utf-8") as f:
                f.write("=" * 80 + "\n")
                f.write("DANCE CALENDAR SCHEDULE\n")
                f.write(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write("=" * 80 + "\n\n")

                for sol_idx, sol in enumerate(solutions, 1):
                    f.write(f"\n{'='*80}\n")
                    f.write(f"SOLUTION {sol_idx}\n")
                    f.write(f"{'='*80}\n\n")
                    f.write(f"{'Couple':<30} {'Start':<20} {'End':<20} {'Window':<10}\n")
                    f.write("-" * 80 + "\n")

                    for pair, info in sol.items():
                        start = info.get("start", "?")
                        end = info.get("end", "?")
                        window = info.get("window", "?")
                        f.write(f"{pair:<30} {str(start):<20} {str(end):<20} {str(window):<10}\n")

                    f.write("\n")

            messagebox.showinfo("Export", f"Schedule exported to {filename}")
            print(f"Schedule saved to {filename}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export TXT: {e}")

    # --- NEW: sort_solutions helper ---
    def sort_solutions(self, solutions):
        """
        Return solutions with each solution's pairs ordered by absolute start (earliest first),
        and the list of solutions ordered by their earliest assigned start.
        """
        def numeric_start(info):
            # Prefer numeric start_index if present
            si = info.get("start_index")
            try:
                return int(si)
            except Exception:
                pass
            # Fallback: parse HH:MM from displayed start string
            s = info.get("start", "")
            m = re.search(r'(\d{1,2}):(\d{2})', str(s))
            if m:
                return int(m.group(1)) * 60 + int(m.group(2))
            return 10**9

        collected = []
        for sol in solutions:
            items = sorted(sol.items(), key=lambda kv: numeric_start(kv[1]))
            ordered = {k: v for k, v in items}
            min_start = min((numeric_start(v) for v in ordered.values()), default=10**9)
            collected.append((min_start, ordered))

        collected.sort(key=lambda t: t[0])
        return [t[1] for t in collected]

    def get_all_tabs_texts(self):
        """Return a dict mapping tab names to their textbox contents."""
        texts = {}
        for tab_name, textbox in self.tab_textboxes.items():
            try:
                content = textbox.get("1.0", "end-1c")
                texts[tab_name] = content
            except Exception:
                texts[tab_name] = ""
        return texts

    def add_day_event(self):
        """Handler for + button: increment days and rebuild tabview."""
        self.x += 1
        self.rebuild_tabview()

    def remove_day_event(self):
        """Handler for - button: decrement days (min 1) and rebuild tabview."""
        if self.x <= 1:
            return
        self.x -= 1
        self.rebuild_tabview()
    
    def add_time_event(self, entry_type):
        """Add 30 min to specified entry type ('start' or 'end')."""
        current_tab = self.tabview.get()
        time_widgets = self.tab_time_widgets.get(current_tab)
        if not time_widgets:
            return

        entry_widget = time_widgets[entry_type]
        current_time = entry_widget.get()
        if not current_time:
            current_time = "08:00" if entry_type == "start" else "14:00"
        
        try:
            hours, minutes = map(int, current_time.split(":"))
        except ValueError:
            return
        
        minutes += 30
        if minutes >= 60:
            hours += 1
            minutes -= 60
        if hours >= 24:
            hours = 0

        new_time = f"{hours:02d}:{minutes:02d}"
        entry_widget.delete(0, "end")
        entry_widget.insert(0, new_time)

    def subtract_time_event(self, entry_type):
        """Subtract 30 min from specified entry type ('start' or 'end')."""
        current_tab = self.tabview.get()
        time_widgets = self.tab_time_widgets.get(current_tab)
        if not time_widgets:
            return

        entry_widget = time_widgets[entry_type]
        current_time = entry_widget.get()
        if not current_time:
            current_time = "08:00" if entry_type == "start" else "14:00"
        
        try:
            hours, minutes = map(int, current_time.split(":"))
        except ValueError:
            return
        
        minutes -= 30
        if minutes < 0:
            hours -= 1
            minutes += 60
        if hours < 0:
            hours += 24

        new_time = f"{hours:02d}:{minutes:02d}"
        entry_widget.delete(0, "end")
        entry_widget.insert(0, new_time)
        
if __name__ == "__main__":
    app = App()
    app.mainloop()