import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
import queue
import os
import glob
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
import time

class AutoUPRGUI:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Auto UPR Data Processing Pipeline")
        
        # Make window fit screen better
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # Set window size to 90% of screen, max 1200x800
        window_width = min(1200, int(screen_width * 0.9))
        window_height = min(800, int(screen_height * 0.9))
        
        self.root.geometry(f"{window_width}x{window_height}")
        
        # Variables
        # REMOVED: self.pa_files = []  # No longer need initial PA files
        self.iterations = []  # List of iterations with their files
        self.current_iteration = 0
        self.slpd_file = None
        self.output_folder = None
        self.progress_queue = queue.Queue()
        self.include_coverage_var = tk.BooleanVar(value=True)  # Always True
        self.key_date_var = tk.StringVar(value="2025-06-30")  # Key date for analysis
        # REMOVED: self.portfolio_mapping = {}
        
        # Initialize with Direct and Reins
        self.iterations.append({
            'pa_files': [],
            'eps_files': [],
            'bt_files': [],
            'name': 'Direct'
        })

        self.iterations.append({
            'pa_files': [],
            'eps_files': [],
            'bt_files': [],
            'name': 'Reins'
        })

        self.iterations.append({
            'SLPD_file': [],
            'name': 'SLPD File'
        })

        self.iterations.append({
            'actuarial_allocation_file': [],
            'name': 'Actuar Allocation'
        })
        
        self.setup_ui()
        
    def setup_ui(self):
        # Create main scrollable frame
        self.main_canvas = tk.Canvas(self.root)
        main_canvas = self.main_canvas
        scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=main_canvas.yview)
        scrollable_frame = ttk.Frame(main_canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: main_canvas.configure(scrollregion=main_canvas.bbox("all"))
        )
        
        main_canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        main_canvas.configure(yscrollcommand=scrollbar.set)
        
        # Enable mouse wheel scrolling
        def _on_mousewheel(event):
            main_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        main_canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
        # Pack canvas and scrollbar
        main_canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Title
        title = tk.Label(scrollable_frame, text="UPR Data Processing Pipeline", 
                        font=("Arial", 16, "bold"))
        title.pack(pady=10)
        
        # REMOVED: PA Files Frame - No longer need initial PA selection
        
        # Iterations Frame
        iterations_frame = tk.LabelFrame(scrollable_frame, text="Step 1: Load required files", 
                                        padx=10, pady=10, font=("Arial", 10, "bold"))
        iterations_frame.pack(fill="x", padx=20, pady=5)
        
        # Iteration controls
        iter_control = tk.Frame(iterations_frame)
        iter_control.pack(fill="x", pady=5)
        
        tk.Label(iter_control, text="Current Batch:", font=("Arial", 10)).pack(side="left", padx=5)
        self.current_iteration_label = tk.Label(
            iter_control, 
            text=self.iterations[self.current_iteration]['name'], 
            font=("Arial", 12, "bold"), fg="blue"
        )
        self.current_iteration_label.pack(side="left", padx=5)


        tk.Button(iter_control, text="📁 Load from Folder", command=self.load_from_folder, 
                bg="#FF5722", fg="white", width=25).pack(side="right", padx=5)
        tk.Button(iter_control, text="🗑️ Remove All Files", command=self.remove_all_files, 
                bg="#9C27B0", fg="white", width=25).pack(side="right", padx=5)

        # Iterations list
        self.iterations_listbox = tk.Listbox(iterations_frame, height=4)
        self.iterations_listbox.pack(fill="x", pady=5)
        self.iterations_listbox.bind('<<ListboxSelect>>', self.on_iteration_select)
        
        # Files Display Frame for current iteration
        files_display_frame = tk.LabelFrame(scrollable_frame, text="Files for Selected Batch",
                                        padx=10, pady=10, font=("Arial", 10, "bold"))
        files_display_frame.pack(fill="x", padx=20, pady=5)

        # Create text widget to show iteration files
        self.iteration_files_text = tk.Text(files_display_frame, height=8, wrap=tk.WORD)
        self.iteration_files_text.pack(fill="both", expand=True, pady=5)

        # Add independent scrolling for iteration files
        def iteration_mousewheel(event):
            self.iteration_files_text.yview_scroll(int(-1*(event.delta/120)), "units")
            return "break"  # Prevent propagation to main window

        self.iteration_files_text.bind("<MouseWheel>", iteration_mousewheel)
        
        # Configure text styles
        self.iteration_files_text.tag_configure("bold", font=("Arial", 10, "bold"))
        self.iteration_files_text.tag_configure("warning", foreground="red")
        
#----------------------------------------------------------------------------------        
#input_key_date 
 
        key_date_frame = tk.LabelFrame(scrollable_frame, text="Step 2: Key Date for Analysis",
                                        padx=10, pady=10, font=("Arial", 10, "bold"))
        key_date_frame.pack(fill="x", padx=20, pady=5)

        # Key date input
        date_container = tk.Frame(key_date_frame)
        date_container.pack(fill="x", pady=5)

        tk.Label(date_container, text="Reference Date (YYYY-MM-DD):",
                font=("Arial", 10)).pack(side="left", padx=5)

        # Add this to __init__ first:
        # self.key_date_var = tk.StringVar(value="2024-12-31")  # Default date

        self.key_date_entry = tk.Entry(date_container,
                                        textvariable=self.key_date_var,
                                        font=("Arial", 10), width=15)
        self.key_date_entry.pack(side="left", padx=5)

        # Explanation label
        explanation = tk.Label(key_date_frame,
                                text="• For key date analysis: Sum by year of this date\n" 
                                    "• For current deferral: Exact date match\n" 
                                    "• For total deferral: All dates >= this date",
                                font=("Arial", 9), fg="#34495e", justify="left")
        explanation.pack(anchor="w", pady=5)



#----------------------------------------------------------------------------------
        # Output Folder Frame
        output_frame = tk.LabelFrame(scrollable_frame, text="step 3: Output Path", 
                                    padx=10, pady=10, font=("Arial", 10, "bold"))
        output_frame.pack(fill="x", padx=20, pady=5)
        
        tk.Button(output_frame, text="Select Output Folder", 
                 command=self.select_output_folder, width=20).pack(side="left", padx=5)
        
        self.output_label = tk.Label(output_frame, text="Default: Current directory", fg="gray")
        self.output_label.pack(side="left", padx=10)
        
        # Options Frame - SIMPLIFIED with just coverage analysis
        '''options_frame = tk.LabelFrame(scrollable_frame, text="Processing Options", 
                                     padx=10, pady=10, font=("Arial", 10, "bold"))
        options_frame.pack(fill="x", padx=20, pady=5)
        
        self.include_coverage_var = tk.BooleanVar(value=True)
        tk.Checkbutton(options_frame, text="Include coverage analysis", 
                      variable=self.include_coverage_var).pack(anchor="w")
        '''
        self.use_multithreading_var = tk.BooleanVar(value=True)  # Always True
        
        # Thread count - optimized default
        import multiprocessing
        optimal_threads = min(multiprocessing.cpu_count() * 2, 16)  # 2x CPU cores, max 16
        self.thread_count_var = tk.IntVar(value=optimal_threads)
        
        # Start Button
        self.start_button = tk.Button(scrollable_frame, text="Start Processing", 
                                     command=self.start_processing,
                                     bg="#4CAF50", fg="white", font=("Arial", 14, "bold"),
                                     height=2, width=25, state="disabled")
        self.start_button.pack(pady=15)
        
        # Progress Frame
        progress_frame = tk.LabelFrame(scrollable_frame, text="Progress", 
                                      padx=10, pady=10, font=("Arial", 10, "bold"))
        progress_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        # Progress bar
        self.progress_bar = ttk.Progressbar(progress_frame, mode='indeterminate')
        self.progress_bar.pack(fill="x", pady=5)
        
        # Progress text
        self.progress_text = scrolledtext.ScrolledText(progress_frame, height=15, wrap="word")
        self.progress_text.pack(fill="both", expand=True)

        # Add independent scrolling for progress text
        def progress_mousewheel(event):
            self.progress_text.yview_scroll(int(-1*(event.delta/120)), "units")
            return "break"  # Prevent propagation to main window

        self.progress_text.bind("<MouseWheel>", progress_mousewheel)
        
        
        # Check progress queue
        self.root.after(100, self.check_progress_queue)
        
        # Initialize the first iteration in the listbox
        self.update_iterations_list()
        self.iterations_listbox.selection_set(0)
            

    def add_iteration(self):
        """Add a new iteration for processing files from different folders"""
        iteration_num = len(self.iterations) + 1
        new_iteration = {
            'pa_files': [],
            'eps_files': [],
            'bt_files': [],
            'name': f'Iteration {iteration_num}'  # Only additional ones get numbered
        }
        self.iterations.append(new_iteration)
        
        # Update listbox and select new iteration
        self.update_iterations_list()
        self.current_iteration = len(self.iterations) - 1
        self.iterations_listbox.selection_clear(0, tk.END)
        self.iterations_listbox.selection_set(self.current_iteration)
        self.on_iteration_select(None)
        
        self.log_progress(f"Added new iteration: {new_iteration['name']}")


    def remove_iteration(self):
        """Remove current iteration (minimum 1 must remain)"""
        if len(self.iterations) <= 1:
            messagebox.showwarning("Warning", "At least one iteration must remain")
            return
            
        if messagebox.askyesno("Confirm", 
                            f"Remove {self.iterations[self.current_iteration]['name']}?"):
            del self.iterations[self.current_iteration]
            
            # Adjust current iteration
            if self.current_iteration >= len(self.iterations):
                self.current_iteration = len(self.iterations) - 1
                
            self.update_iterations_list()
            self.iterations_listbox.selection_set(self.current_iteration)
            self.on_iteration_select(None)

    def update_iteration_pa(self):
        """Update PA files for current iteration"""
        files = filedialog.askopenfilenames(
            title=f"Select PA files for {self.iterations[self.current_iteration]['name']}",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if files:
            self.iterations[self.current_iteration]['pa_files'] = list(files)
            self.update_iterations_list()
            if hasattr(self, 'iteration_files_text'):
                self.update_iteration_display()
            self.check_ready_to_start()
    
    def load_from_folder(self):
        """Load all files from a selected folder based on naming patterns"""
        # Show info about file selection for folder
        messagebox.showinfo("Folder Selection", 
                           "In the next dialog:\n" 
                           "• Navigate to your folder containing UPR files\n" 
                           "• You can see all files in the folder\n" 
                           "• Choose ANY file from the wanted folder to select it\n" 
                           "• The entire folder will be used for loading")
        
        # Use file dialog to show folder contents, then get the directory
        temp_file = filedialog.askopenfilename(title="Select Any File in the Folder Containing UPR Files (folder will be used)")
        if not temp_file:
            return
        folder = os.path.dirname(temp_file)
        if not folder:
            return
            
        # Show pattern configuration dialog
        if not self.show_pattern_dialog(folder):
            return
    
    def show_pattern_dialog(self, folder):
        """Show dialog to configure file naming patterns"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Configure File Naming Patterns")
        dialog.geometry("700x600")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Center the dialog
        dialog.geometry("+%d+%d" % (
            self.root.winfo_rootx() + 50,
            self.root.winfo_rooty() + 50
        ))
        
        # Title
        tk.Label(dialog, text="Configure File Naming Patterns", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        tk.Label(dialog, text=f"Scanning folder: {folder}", 
                font=("Arial", 10), fg="blue").pack(pady=5)
        
        # Create main frame with scrollbar
        main_frame = tk.Frame(dialog)
        main_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Create canvas and scrollbar
        canvas = tk.Canvas(main_frame)
        scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Pack canvas and scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Add mouse wheel scrolling
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
        # Create frame for pattern inputs (now inside scrollable area)
        pattern_frame = tk.Frame(scrollable_frame)
        pattern_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Default patterns (you can customize these)
        patterns = {
            'PA Files': {'pattern': '*PA*.csv', 'description': 'Portfolio mapping files'},
            'EPS Files': {'pattern': '*EPS*.csv', 'description': 'Exposure Period Split files'},  
            'BT Files': {'pattern': '*BT*.csv', 'description': 'Business Transaction files'},
            'SLPD File': {'pattern': '*SL*.xlsx', 'description': 'Subledger Posted Data file'},
            'Actuar Allocation': {'pattern': '*UPR*.xlsx', 'description': 'Actuar Allocation file'}
        }
        
        # Create pattern input fields
        pattern_vars = {}
        for file_type, info in patterns.items():
            frame = tk.LabelFrame(pattern_frame, text=file_type, padx=10, pady=5)
            frame.pack(fill="x", pady=5)
            
            tk.Label(frame, text=info['description'], font=("Arial", 9), fg="gray").pack(anchor="w")
            
            pattern_var = tk.StringVar(value=info['pattern'])
            pattern_vars[file_type] = pattern_var
            
            entry_frame = tk.Frame(frame)
            entry_frame.pack(fill="x", pady=2)
            
            tk.Label(entry_frame, text="Pattern:", width=8).pack(side="left")
            tk.Entry(entry_frame, textvariable=pattern_var, font=("Consolas", 9)).pack(side="left", fill="x", expand=True, padx=5)
            
            # Show matching files count
            import glob
            matching_files = glob.glob(os.path.join(folder, info['pattern']))
            tk.Label(entry_frame, text=f"({len(matching_files)} files)", 
                    fg="green" if matching_files else "red", width=12).pack(side="right")
        
        
        # Preview frame
        preview_frame = tk.LabelFrame(pattern_frame, text="File Preview", padx=10, pady=5)
        preview_frame.pack(fill="both", expand=True, pady=5)
        
        import tkinter.scrolledtext as scrolledtext
        preview_text = scrolledtext.ScrolledText(preview_frame, height=8, wrap="word", font=("Consolas", 9))
        preview_text.pack(fill="both", expand=True)
        
        # Make preview frame scroll independently 
        def preview_mousewheel(event):
            preview_text.yview_scroll(int(-1*(event.delta/120)), "units")
            return "break"  # Prevent event from propagating to main window
        
        preview_text.bind("<MouseWheel>", preview_mousewheel)
        preview_frame.bind("<MouseWheel>", preview_mousewheel)
        
        def update_preview():
            preview_text.delete(1.0, tk.END)
            import glob
            
            for file_type, pattern_var in pattern_vars.items():
                pattern = pattern_var.get()
                matching_files = glob.glob(os.path.join(folder, pattern))
                
                preview_text.insert(tk.END, f"{file_type} (Pattern: {pattern}):\n", "bold")
                if matching_files:
                    for file_path in sorted(matching_files):
                        preview_text.insert(tk.END, f"  ✓ {os.path.basename(file_path)}\n")
                else:
                    preview_text.insert(tk.END, f"  ❌ No matching files found\n", "error")
                preview_text.insert(tk.END, f"\n")
        
        # Update preview initially and when patterns change
        update_preview()
        for pattern_var in pattern_vars.values():
            pattern_var.trace('w', lambda *args: update_preview())
        
        # Buttons (outside scrollable area - always visible at bottom)
        button_frame = tk.Frame(dialog)
        button_frame.pack(side="bottom", pady=10)
        
        result = tk.BooleanVar()
        
        def on_load():
            # Perform the actual loading
            try:
                import glob
                total_loaded = 0
                
                def assign_files_by_type(files, file_type):
                    """Assign files to Direct (batch 0) or Reins (batch 1) based on D/R patterns"""
                    direct_files = []
                    reins_files = []
                    
                    for file in files:
                        filename = Path(file).name
                        # Check for D patterns: D_BT, BT_D, D_PA, PA_D, D_EPS, EPS_D
                        if f'D_{file_type}' in filename or f'{file_type}_D' in filename:
                            direct_files.append(file)
                        # Check for R patterns: R_BT, BT_R, R_PA, PA_R, R_EPS, EPS_R  
                        elif f'R_{file_type}' in filename or f'{file_type}_R' in filename:
                            reins_files.append(file)
                    
                    return direct_files, reins_files
                
                # Load PA files
                pa_pattern = pattern_vars['PA Files'].get()
                pa_files = glob.glob(os.path.join(folder, pa_pattern))
                if pa_files:
                    direct_pa, reins_pa = assign_files_by_type(pa_files, 'PA')
                    if direct_pa:
                        self.iterations[0]['pa_files'] = direct_pa
                        total_loaded += len(direct_pa)
                    if reins_pa:
                        self.iterations[1]['pa_files'] = reins_pa
                        total_loaded += len(reins_pa)
                
                # Load EPS files  
                eps_pattern = pattern_vars['EPS Files'].get()
                eps_files = glob.glob(os.path.join(folder, eps_pattern))
                if eps_files:
                    direct_eps, reins_eps = assign_files_by_type(eps_files, 'EPS')
                    if direct_eps:
                        self.iterations[0]['eps_files'] = direct_eps
                        total_loaded += len(direct_eps)
                    if reins_eps:
                        self.iterations[1]['eps_files'] = reins_eps
                        total_loaded += len(reins_eps)
                
                # Load BT files
                bt_pattern = pattern_vars['BT Files'].get()
                bt_files = glob.glob(os.path.join(folder, bt_pattern))
                if bt_files:
                    direct_bt, reins_bt = assign_files_by_type(bt_files, 'BT')
                    if direct_bt:
                        self.iterations[0]['bt_files'] = direct_bt
                        total_loaded += len(direct_bt)
                    if reins_bt:
                        self.iterations[1]['bt_files'] = reins_bt
                        total_loaded += len(reins_bt)
                
                # Load SLPD file (shared across batches)
                slpd_pattern = pattern_vars['SLPD File'].get()
                slpd_files = glob.glob(os.path.join(folder, slpd_pattern))
                slpd_files = [f for f in slpd_files if not os.path.basename(f).startswith('~$')]
                if slpd_files:
                    self.slpd_file = slpd_files[0]  # Take first match
                    # SLPD file loaded - no UI label to update
                    self.iterations[2]['SLPD_file'] = [slpd_files[0]]
                    total_loaded += 1
                
                 # Load ACTUARIAL Allocation file (shared across batches)
                if len(self.iterations) > 3:  # Check if 4th iteration exists
                    actuarial_pattern = pattern_vars['Actuar Allocation'].get()
                    actuarial_files = glob.glob(os.path.join(folder, actuarial_pattern))
                    # Filter out Excel temporary lock files (start with ~$) 
                    actuarial_files = [f for f in actuarial_files if not os.path.basename(f).startswith('~$')]
                    if actuarial_files:
                        self.iterations[3]['actuarial_allocation_file'] = [actuarial_files[0]]  # Should match line 60
                # Take first match
                        total_loaded += 1
                        self.log_progress(f"📊 Loaded ACTUARIAL allocation file:{Path(actuarial_files[0]).name}")


                # Update UI
                self.update_iterations_list()
                self.check_ready_to_start()
                
                # Set first iteration as selected
                if len(self.iterations) > 0:
                    self.current_iteration = 0
                    self.iterations_listbox.selection_set(0)
                    if hasattr(self, 'current_iteration_label'):
                        self.current_iteration_label.config(text=self.iterations[0]['name'])
                    if hasattr(self, 'iteration_files_text'):
                        self.update_iteration_display()
                
                result.set(True)
                dialog.destroy()
                
                messagebox.showinfo("Success", f"Successfully loaded {total_loaded} files from folder!")
                self.log_progress(f"📁 Loaded {total_loaded} files from folder: {folder}")
                
                # Fix scrolling by resetting focus and rebinding mousewheel
                self.root.focus_set()
                
                # Force refresh of mousewheel binding
                def refresh_mousewheel():
                    def _on_mousewheel(event):
                        self.main_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
                    self.root.bind_all("<MouseWheel>", _on_mousewheel)
                
                # Call after a short delay to ensure UI is fully updated
                self.root.after(100, refresh_mousewheel)
                
            except Exception as e:
                import traceback
                error_details = traceback.format_exc() # Debug print
                messagebox.showerror("Error", f"Failed to load files from folder:\n{str(e)}\n\nFull error:\n{error_details}")
        
        def on_cancel():
            result.set(False)
            dialog.destroy()
        
        tk.Button(button_frame, text="Cancel", command=on_cancel,
                bg="#f44336", fg="white", width=15).pack(side="left", padx=10)
        tk.Button(button_frame, text="Load Files", command=on_load,
                bg="#4CAF50", fg="white", width=15).pack(side="right", padx=10)
        
        dialog.wait_window()
        return result.get()
            
    def on_iteration_select(self, event):
        """Handle iteration selection from listbox"""
        selection = self.iterations_listbox.curselection()
        if selection:
            self.current_iteration = selection[0]
            self.current_iteration_label.config(text=self.iterations[self.current_iteration]['name'])

            # Update the file display for the selected iteration
            if hasattr(self, 'iteration_files_text'):
                self.update_iteration_display()
            

    def update_iteration_display(self):
        self.iteration_files_text.delete(1.0, tk.END)

        if hasattr(self, 'current_iteration') and self.current_iteration < len(self.iterations):
            current_iter = self.iterations[self.current_iteration]

            if current_iter['name'] == 'SLPD File':
                if current_iter.get('SLPD_file'):
                    self.iteration_files_text.insert(tk.END, "SLPD File:\n", "bold")
                    slpd_files = current_iter['SLPD_file']
                    if isinstance(slpd_files, list):
                        for f in slpd_files:
                            self.iteration_files_text.insert(tk.END, f"  • {Path(f).name}\n")
                    else:
                        self.iteration_files_text.insert(tk.END, f"  • {Path(slpd_files).name}\n")
                else:
                    self.iteration_files_text.insert(tk.END, "No SLPD file loaded\n", "warning")
            elif current_iter['name'] == 'Actuar Allocation':
                if current_iter.get('actuarial_allocation_file'):
                    self.iteration_files_text.insert(tk.END, "ACTUARIAL Allocation File:\n", "bold")
                    actuarial_files = current_iter['actuarial_allocation_file']
                    if isinstance(actuarial_files, list):
                        for f in actuarial_files:
                            self.iteration_files_text.insert(tk.END, f"  • {Path(f).name}\n")
                    else:
                        self.iteration_files_text.insert(tk.END, f"  • {Path(actuarial_files).name}\n")
                else:
                    self.iteration_files_text.insert(tk.END, "No Actuar Allocation file loaded\n", "warning")
            else:
                if current_iter['pa_files']:
                    self.iteration_files_text.insert(tk.END, "PA Files:\n", "bold")
                    for f in current_iter['pa_files']:
                        self.iteration_files_text.insert(tk.END, f"  • {Path(f).name}\n")

                if current_iter['eps_files']:
                    self.iteration_files_text.insert(tk.END, "\nEPS Files:\n", "bold")
                    for f in current_iter['eps_files']:
                        self.iteration_files_text.insert(tk.END, f"  • {Path(f).name}\n")

                if current_iter['bt_files']:
                    self.iteration_files_text.insert(tk.END, "\nBT Files:\n", "bold")
                    for f in current_iter['bt_files']:
                        self.iteration_files_text.insert(tk.END, f"  • {Path(f).name}\n")
                else:
                    self.iteration_files_text.insert(tk.END, "No files loaded\n", "warning")

    def update_iterations_list(self):
        """Update the iterations listbox"""
        if self.iterations_listbox:
            self.iterations_listbox.delete(0, tk.END)
        for i, iteration in enumerate(self.iterations):
            if iteration['name'] == 'SLPD File':
                slpd_files = iteration.get('SLPD_file', [])
                if isinstance(slpd_files, str):
                    slpd_count = 1 if slpd_files else 0
                else:
                    slpd_count = len(slpd_files)
                self.iterations_listbox.insert(tk.END, 
                    f"{iteration['name']} - Files: {slpd_count}")
            elif iteration['name'] == 'Actuar Allocation':  # ADD THIS
                actuarial_files = iteration.get('actuarial_allocation_file', [])
                if isinstance(actuarial_files, str):
                    actuarial_count = 1 if actuarial_files else 0
                else:
                    actuarial_count = len(actuarial_files)
                self.iterations_listbox.insert(tk.END,
                    f"{iteration['name']} - Files: {actuarial_count}")
            else:
                pa_count = len(iteration.get('pa_files',[]))
                eps_count = len(iteration.get('eps_files',[]))
                bt_count = len(iteration.get('bt_files',[]))
                
                # Check if any files are loaded
                if pa_count == 0 and eps_count == 0 and bt_count == 0:
                    self.iterations_listbox.insert(tk.END, 
                        f"{iteration['name']} - No files loaded")
                else:
                    self.iterations_listbox.insert(tk.END, 
                        f"{iteration['name']} - PA: {pa_count}, EPS: {eps_count}, BT: {bt_count}")
                
    def add_eps_files(self):
        files = filedialog.askopenfilenames(
            title=f"Select EPS CSV files for {self.iterations[self.current_iteration]['name']}",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if files:
            self.iterations[self.current_iteration]['eps_files'].extend(files)
            self.update_iterations_list()
            if hasattr(self, 'iteration_files_text'):
                self.update_iteration_display()
            self.check_ready_to_start()
    
    def add_bt_files(self):
        files = filedialog.askopenfilenames(
            title=f"Select BT CSV files for {self.iterations[self.current_iteration]['name']}",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if files:
            self.iterations[self.current_iteration]['bt_files'].extend(files)
            self.update_iterations_list()
            if hasattr(self, 'iteration_files_text'):
                self.update_iteration_display()
            self.check_ready_to_start()
            

    def clear_pa_files(self):
        self.iterations[self.current_iteration]['pa_files'] = []
        self.update_iterations_list()
        if hasattr(self, 'iteration_files_text'):
            self.update_iteration_display()
        self.check_ready_to_start()
    
    def clear_eps_files(self):
        self.iterations[self.current_iteration]['eps_files'] = []
        self.update_iterations_list()
        if hasattr(self, 'iteration_files_text'):
            self.update_iteration_display()
        self.check_ready_to_start()
        
    def clear_bt_files(self):
        self.iterations[self.current_iteration]['bt_files'] = []
        self.update_iterations_list()
        if hasattr(self, 'iteration_files_text'):
            self.update_iteration_display()
        self.check_ready_to_start()
    
    def remove_all_files(self):
        """Remove all files from all iterations and SLPD"""
        if messagebox.askyesno("Confirm", "Remove all loaded files from all iterations?"):
            # Clear all iterations
            for iteration in self.iterations:
                if 'pa_files' in iteration:
                    iteration['pa_files'] = []
                if 'eps_files' in iteration:
                    iteration['eps_files'] = []
                if 'bt_files' in iteration:
                    iteration['bt_files'] = []
                if 'SLPD_file' in iteration:
                    iteration['SLPD_file'] = []
                if 'actuarial_allocation_file' in iteration:
                    iteration['actuarial_allocation_file'] = []
            
            # Clear SLPD file reference
            self.slpd_file = None
            
            # Update UI
            self.update_iterations_list()
            if hasattr(self, 'iteration_files_text'):
                self.update_iteration_display()
            self.check_ready_to_start()
            
            messagebox.showinfo("Success", "All files removed from all iterations!")
            
    def select_output_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder = folder
            self.output_label.config(text=folder)
            

#====================================================================================

    def _generate_ratio_sheet(self, data, cre_filter=None):
        """Generate ratio sheet: ACC, Z3100 ratio, Z5000 ratio, Z1010 ratio - shows ALL ACC from main output"""

        
        
        
        # Filter for specific CRE elements
        if cre_filter is None:
            cre_elements = ['Z3100', 'Z5000', 'Z1010']  # Default
        else:
            cre_elements = cre_filter
        ratio_data = data[data['cost or revenue element'].isin(cre_elements)].copy()
        
        # Get all unique accounting portfolios from ratio data
        all_accs = set(ratio_data['accounting portfolio'].unique())

        result_rows = []
        
        # Process each accounting portfolio (even if no CRE data)
        for acc in all_accs:
            row = {'accounting portfolio': acc}
            
            # Get data for this ACC
            acc_data = ratio_data[ratio_data['accounting portfolio'] == acc]
            
            for cre in cre_elements:
                cre_data = acc_data[acc_data['cost or revenue element'] == cre]
                
                if not cre_data.empty:
                    # current = cre_data['current deferral rate'].sum()
                    # total = cre_data['total deferral rate'].sum()
                    # # Handle division by zero
                    ratio = cre_data['ratio'].iloc[0]
                    row[f'{cre}_ratio'] = ratio
                else:
                    row[f'{cre}_ratio'] = 0

            result_rows.append(row)

        return pd.DataFrame(result_rows).sort_values('accounting portfolio')


#=============================================================================================

    def check_ready_to_start(self):
        # MODIFIED: Check at least one bt, SLPD, PA and EPS files
        ready_1 = False
        ready_2 = False
        for iteration in self.iterations:
            if (iteration.get('pa_files') and 
                iteration.get('eps_files') and 
                iteration.get('bt_files')):
                ready_1 = True
            # Check if this iteration has SLPD file
            elif iteration.get('SLPD_file'):            
                ready_2 = True

        if ready_1 and ready_2:
            self.start_button.config(state="normal")
        else:
            self.start_button.config(state="disabled")
            
    def log_progress(self, message):
        self.progress_queue.put(message)
        
    def check_progress_queue(self):
        try:
            while True:
                message = self.progress_queue.get_nowait()
                self.progress_text.insert(tk.END, message + "\n")
                self.progress_text.see(tk.END)
        except queue.Empty:
            pass
        self.root.after(100, self.check_progress_queue)
        
    def start_processing(self):
    # Validation first
        if not any(iteration['pa_files'] and iteration['eps_files'] and iteration['bt_files'] for iteration in self.iterations):
            messagebox.showerror("Error", 
                "At least one iteration (Direct or Reins) must have both PA and EPS files.")
            return
        
        # # Create confirmation dialog
        # if not self.show_confirmation_dialog():
        #     return
            
        # Proceed with processing...
        self.start_button.config(state="disabled", text="Processing...")
        self.progress_bar.start()
        
        # Clear progress text
        self.progress_text.delete(1.0, tk.END)
        
        # Start processing in separate thread
        thread = threading.Thread(target=self.process_data)
        thread.daemon = True
        thread.start()

    def show_confirmation_dialog(self):
        """Show confirmation dialog with file summary"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Confirm Processing")
        dialog.geometry("600x500")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Center the dialog
        dialog.geometry("+%d+%d" % (
            self.root.winfo_rootx() + 50,
            self.root.winfo_rooty() + 50
        ))
        
        # Title
        tk.Label(dialog, text="Confirm File Processing", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        # File summary
        frame = tk.Frame(dialog)
        frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        text_widget = scrolledtext.ScrolledText(frame, height=20, wrap="word")
        text_widget.pack(fill="both", expand=True)
        
        # Build summary text
        summary = "FILES SELECTED FOR PROCESSING:\n" + "="*50 + "\n\n"
        
        for iteration in self.iterations:
            summary += f"{iteration['name'].upper()}:\n"
            summary += f"  PA Files: {len(iteration['pa_files'])}\n"
            for f in iteration['pa_files']:
                summary += f"    • {Path(f).name}\n"
            
            summary += f"  EPS Files: {len(iteration['eps_files'])}\n"
            for f in iteration['eps_files']:
                summary += f"    • {Path(f).name}\n"
                
            summary += f"  BT Files: {len(iteration['bt_files'])}\n"
            for f in iteration['bt_files']:
                summary += f"    • {Path(f).name}\n"
            summary += "\n"
        
        if self.slpd_file:
            summary += f"SLPD FILE:\n  • {Path(self.slpd_file).name}\n\n"
        else:
            summary += "SLPD FILE: None selected\n\n"
        
        summary += f"OUTPUT FOLDER: {self.output_folder or 'Current directory'}\n"
        
        text_widget.insert(tk.END, summary)
        text_widget.config(state="disabled")
        
        # Buttons
        button_frame = tk.Frame(dialog)
        button_frame.pack(pady=10)
        
        result = tk.BooleanVar()
        
        def on_confirm():
            result.set(True)
            dialog.destroy()
            
        def on_cancel():
            result.set(False)
            dialog.destroy()
        
        tk.Button(button_frame, text="Cancel", command=on_cancel,
                bg="#f44336", fg="white", width=15).pack(side="left", padx=10)
        tk.Button(button_frame, text="Start Processing", command=on_confirm,
                bg="#4CAF50", fg="white", width=15).pack(side="right", padx=10)
        
        dialog.wait_window()
        return result.get()
        
    def process_data(self):
        try:
            import pandas as pd
            import numpy as np
            from datetime import datetime 

            start_time = time.time()
            self.log_progress("=== Auto UPR Data Processing Started ===\n")
            
            # Import the processing functions
            from auto_upr_finallee import (
                load_mapping_from_multiple_pa,
                process_eps_with_pa_mapping,
                process_bt_with_mapping,
                get_valid_accounting_portfolios_from_eps_bt,
                check_slpd_coverage,
                add_calculated_columns
            )
            
            # Import our optimized SLPD function
            from optimized_slpd import process_slpd_sheet_multithreaded
            
            # --- NEW: Get the reference date from the GUI input ---
            ref_date_str = self.key_date_var.get()
            try:
                ref_date = pd.to_datetime(ref_date_str)
                self.log_progress(f"Using Reference Date: {ref_date.strftime('%Y-%m-%d')}")
            except ValueError:
                self.log_progress(f"❌ Error: Invalid Reference Date format '{ref_date_str}'. Please use YYYY-MM-DD.")
                self.root.after(0, lambda: messagebox.showerror("Error", "Invalid Reference Date format. Please use YYYY-MM-DD."))
                return # Stop processing if date is invalid
            
            # Step 1: Process all iterations
            all_eps_data = pd.DataFrame()
            all_bt_data = pd.DataFrame()
            all_bt_for_act_allocation = pd.DataFrame()
            all_portfolio_level_eps = pd.DataFrame()
            complete_portfolio_mapping = {}  # Accumulate all mappings
            
            
            # Debug tracking for specific portfolio
            debug_act_portfolio = 'ACT_2DP_2600101_2024_O3_TRAVEL'
            debug_acc_portfolio = 'ACC_2DP_00026_2024_O3_PA_ANNUAL'
            
            for iter_idx, iteration in enumerate(self.iterations):
                # Skip SLPD iteration - it doesn't have pa_files/eps_files/bt_files
                if iteration['name'] == 'SLPD File' or iteration['name'] == 'Actuar Allocation':
                    continue
                    
                self.log_progress(f"\n📊 Processing {iteration['name']}")
                self.log_progress("=" * 50)
                
                # Debug: Check if target portfolio is in current iteration data before processing
                self.log_progress(f"🔍 DEBUG [{iteration['name']}]: Starting iteration processing...")
                
                # Load PA mappings for this iteration
                self.log_progress(f"🔗 Loading PA mappings for {iteration['name']}...")
                iteration_mapping = load_mapping_from_multiple_pa(iteration['pa_files'])
                self.log_progress(f"✅ Loaded {len(iteration_mapping)} mappings")
                
                # Add to complete mapping
                complete_portfolio_mapping.update(iteration_mapping)
                
                # Process EPS files with multithreading if enabled
                if iteration['eps_files']:
                    self.log_progress(f"\n📄 Processing {len(iteration['eps_files'])} EPS files...")
                    
                    if self.use_multithreading_var.get() and len(iteration['eps_files']) > 1:
                        # Process EPS files in parallel with more threads
                        eps_results = []
                        portfolio_level_results = [] 
                        thread_count = min(self.thread_count_var.get(), len(iteration['eps_files']))
                        with ThreadPoolExecutor(max_workers=thread_count) as executor:
                            futures = {
                                executor.submit(process_eps_with_pa_mapping, eps_file, iteration_mapping, ref_date): eps_file
                                for eps_file in iteration['eps_files']
                            }
                            
                            for future in as_completed(futures):
                                eps_file = futures[future]
                                try:
                                    eps_mapped, portfolio_level_eps = future.result()  # Unpack the tuple
                                    eps_results.append(eps_mapped)
                                    portfolio_level_results.append(portfolio_level_eps)
                                    self.log_progress(f"  ✓ Processed: {Path(eps_file).name}")
                                except Exception as e:
                                    self.log_progress(f"  ❌ Error processing {Path(eps_file).name}: {e}")
                        
                        # Combine results
                        for eps_mapped in eps_results:
                            if all_eps_data.empty:
                                all_eps_data = eps_mapped
                            else:
                                all_eps_data = pd.concat([all_eps_data, eps_mapped],
                                                       ignore_index=True).drop_duplicates()
                        
                        for portfolio_eps in portfolio_level_results:
                            if all_portfolio_level_eps.empty:
                                all_portfolio_level_eps = portfolio_eps
                            else:
                                all_portfolio_level_eps = pd.concat([all_portfolio_level_eps, portfolio_eps],
                                                                ignore_index=True).drop_duplicates()
                    else:
                        # Sequential processing
                        for i, eps_file in enumerate(iteration['eps_files'], 1):
                            self.log_progress(f"  File {i}: {Path(eps_file).name}")
                            eps_mapped, portfolio_level_eps = process_eps_with_pa_mapping(eps_file, iteration_mapping, ref_date)
                            
                            if all_eps_data.empty:
                                all_eps_data = eps_mapped
                            else:
                                all_eps_data = pd.concat([all_eps_data, eps_mapped], 
                                                       ignore_index=True).drop_duplicates()

                            # Accumulate portfolio-level EPS data
                            if all_portfolio_level_eps.empty:
                                all_portfolio_level_eps = portfolio_level_eps.copy()
                            else:
                                all_portfolio_level_eps = pd.concat([all_portfolio_level_eps, portfolio_level_eps], ignore_index=True).drop_duplicates()

                    self.log_progress(f"✅ EPS data now has {len(all_eps_data)} total rows")
                    
                    # Debug: Check if target portfolio exists in EPS data after this iteration
                    if not all_eps_data.empty:
                        debug_eps_check = all_eps_data[all_eps_data['accounting portfolio'] == debug_acc_portfolio]
                        if not debug_eps_check.empty:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: Found {len(debug_eps_check)} rows for {debug_acc_portfolio} in EPS data")
                        else:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: {debug_acc_portfolio} NOT found in EPS data")
                
                # Process BT files with multithreading if enabled
                if iteration['bt_files']:
                    self.log_progress(f"\n💰 Processing {len(iteration['bt_files'])} BT files...")
                    
                    if self.use_multithreading_var.get() and len(iteration['bt_files']) > 1:
                        # Process BT files in parallel with more threads
                        bt_results = []
                        bt_act_results = []
                        thread_count = min(self.thread_count_var.get(), len(iteration['bt_files']))
                        with ThreadPoolExecutor(max_workers=thread_count) as executor:
                            futures = {
                                executor.submit(process_bt_with_mapping, bt_file, iteration_mapping, ref_date): bt_file
                                for bt_file in iteration['bt_files']
                            }
                            
                            for future in as_completed(futures):
                                bt_file = futures[future]
                                try:
                                    result, result_for_accounting_allocation = future.result()
                                    if not bt_results.empty():
                                        bt_results.append(result)
                                    if not bt_act_results.empty():
                                        bt_act_results.append(result_for_accounting_allocation)
                                    self.log_progress(f"  ✓ Processed: {Path(bt_file).name}")
                                except Exception as e:
                                    self.log_progress(f"  ❌ Error processing {Path(bt_file).name}: {e}")
                        
                        # Combine results
                        for bt_data in bt_results:
                            if all_bt_data.empty:
                                all_bt_data = bt_data
                            else:
                                all_bt_data = pd.concat([all_bt_data, bt_data], ignore_index=True)


                         # After combining bt_results
                        if bt_act_results:
                            combined_bt_act = pd.concat(bt_act_results, ignore_index=True)
                            all_bt_for_act_allocation = pd.concat([all_bt_for_act_allocation, combined_bt_act],
                                                                ignore_index=True)
                        
                        # Aggregate after combining all
                        all_bt_data = all_bt_data.groupby(['accounting portfolio', 'cost or revenue element']).agg({
                        'BT sum': 'sum',
                        'key_date': 'max'  # Keep this - it's already correct!
                    }).reset_index()
                    else:
                        # Sequential processing
                        for i, bt_file in enumerate(iteration['bt_files'], 1):
                            self.log_progress(f"  File {i}: {Path(bt_file).name}")
                            bt_data, bt_for_accounting_allocation = process_bt_with_mapping(bt_file, iteration_mapping, ref_date)
                            
                            if all_bt_for_act_allocation.empty:
                                all_bt_for_act_allocation = bt_for_accounting_allocation
                            else:
                                all_bt_for_act_allocation = pd.concat([all_bt_for_act_allocation, bt_for_accounting_allocation], ignore_index=True)
                            
                            if all_bt_data.empty:
                                all_bt_data = bt_data
                            else:
                                all_bt_data = pd.concat([all_bt_data, bt_data], ignore_index=True)
                                all_bt_data = all_bt_data.groupby(['accounting portfolio', 'cost or revenue element']).agg({
                                    'BT sum': 'sum',
                                    'current quarter': 'first',
                                    'max key date': 'first'  # Keep the "0" value
                                }).reset_index()
                                # Add missing columns that BT processing now includes
                                if 'current quarter' not in all_bt_data.columns:
                                    all_bt_data['current quarter'] = ref_date.strftime('%Y-%m-%d')
                                if 'max key date' not in all_bt_data.columns:
                                    all_bt_data['max key date'] = '0'
                                                    
                    self.log_progress(f"✅ BT data now has {len(all_bt_data)} total rows")
                    
                    # Debug: Check if target portfolio exists in BT data after this iteration
                    if not all_bt_data.empty:
                        debug_bt_check = all_bt_data[all_bt_data['accounting portfolio'] == debug_acc_portfolio]
                        if not debug_bt_check.empty:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: Found {len(debug_bt_check)} rows for {debug_acc_portfolio} in BT data")
                        else:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: {debug_acc_portfolio} NOT found in BT data")
                    
                    # Debug: Check ACT portfolio in BT for act allocation
                    if not all_bt_for_act_allocation.empty:
                        debug_bt_act_check = all_bt_for_act_allocation[all_bt_for_act_allocation['Portfolio'] == debug_act_portfolio]
                        if not debug_bt_act_check.empty:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: Found {len(debug_bt_act_check)} rows for {debug_act_portfolio} in BT-for-ACT data")
                        else:
                            self.log_progress(f"🔍 DEBUG [{iteration['name']}]: {debug_act_portfolio} NOT found in BT-for-ACT data")
            
            self.log_progress(f"\n📈 All iterations processed:")
            self.log_progress(f"   Total EPS rows: {len(all_eps_data)}")
            self.log_progress(f"   Total BT rows: {len(all_bt_data)}")
            self.log_progress(f"   Total portfolio mappings: {len(complete_portfolio_mapping)}")
            

            # EXTRACT MAX YEAR FROM EPS FOR SLPD FILTERING
            eps_max_year = None
            if not all_eps_data.empty and 'max key date' in all_eps_data.columns:
                try:
                    eps_dates = pd.to_datetime(all_eps_data['max key date'], errors='coerce')
                    eps_max_year = eps_dates.dt.year.max()
                    self.log_progress(f"🔍 EPS max year extracted for SLPD filtering: {eps_max_year}")
                except Exception as e:
                    self.log_progress(f"⚠️  Could not extract year from EPS key_date: {e}")
                    eps_max_year = None
            else:
                self.log_progress(f"⚠️  No EPS data or key_date column found for year filtering")

            # Step 2: Filter EPS to max key_date per ACC+CRE group, then merge with BT
            self.log_progress("\n🔄 Step 2: Filtering EPS to max key_date per ACC+CRE group...")
            
            if not all_eps_data.empty:
                 # Convert max key date to datetime for proper max filtering
                all_eps_data['key_date_dt'] = pd.to_datetime(all_eps_data['max key date'], errors='coerce')

                # Get max key_date for each ACC+CRE combination
                eps_max_dates = all_eps_data.groupby(['accounting portfolio', 'cost or revenue element'])['key_date_dt'].max().reset_index()
                eps_max_dates.columns = ['accounting portfolio', 'cost or revenue element', 'max_key_date']
                
                # Filter EPS to only max dates per ACC+CRE
                eps_filtered = all_eps_data.merge(eps_max_dates, on=['accounting portfolio', 'cost or revenue element'])
                eps_filtered = eps_filtered[eps_filtered['key_date_dt'] == eps_filtered['max_key_date']]
                eps_filtered = eps_filtered.drop(['key_date_dt', 'max_key_date'], axis=1)
                
                self.log_progress(f"✅ EPS filtered from {len(all_eps_data)} to {len(eps_filtered)} rows (max key_date per ACC+CRE)")
                
                # Debug: Check if target portfolio exists in filtered EPS
                debug_eps_filtered_check = eps_filtered[eps_filtered['accounting portfolio'] == debug_acc_portfolio]
                if not debug_eps_filtered_check.empty:
                    self.log_progress(f"🔍 DEBUG [EPS FILTER]: Found {len(debug_eps_filtered_check)} rows for {debug_acc_portfolio} in filtered EPS")
                else:
                    self.log_progress(f"🔍 DEBUG [EPS FILTER]: {debug_acc_portfolio} NOT found in filtered EPS")
            else:
                eps_filtered = all_eps_data.copy()
            
            self.log_progress("\n🔄 Step 2.5: Merging filtered EPS with BT data...")
            
            # Create comprehensive dataset including all BT groups (not just those in EPS)
            if not all_bt_data.empty and not eps_filtered.empty:
                # Use outer merge to get both EPS+BT and BT-only combinations
                combined = eps_filtered.merge(
                    all_bt_data.drop(columns=['current quarter'], errors='ignore'),
                    on=['accounting portfolio', 'cost or revenue element'],
                    how='outer',
                    suffixes=('', '_bt')
                )
                
                # Fill missing values
                combined['BT sum'] = combined['BT sum'].fillna(0)
                combined['current quarter'] = combined['current quarter'].fillna(all_bt_data['current quarter'].iloc[0] if not all_bt_data.empty else '')
                combined['max key date'] = combined['max key date'].fillna("0")
                combined['current deferral rate'] = combined['current deferral rate'].fillna(0)
                combined['total deferral rate'] = combined['total deferral rate'].fillna(0)
                combined['ratio'] = combined['ratio'].fillna(0)

            elif not eps_filtered.empty:
                combined = eps_filtered.copy()
                combined['BT sum'] = None
            elif not all_bt_data.empty:
                combined = all_bt_data.copy()
                # Add EPS columns with defaults
                combined['current deferral rate'] = 0
                combined['total deferral rate'] = 0
                combined['ratio'] = 0
            else:
                combined = pd.DataFrame()
                
            self.log_progress(f"✅ Merge completed: {len(combined)} rows\n")
            
            # Debug: Check if target portfolio exists in combined EPS-BT data
            if not combined.empty:
                debug_combined_check = combined[combined['accounting portfolio'] == debug_acc_portfolio]
                if not debug_combined_check.empty:
                    self.log_progress(f"🔍 DEBUG [EPS-BT MERGE]: Found {len(debug_combined_check)} rows for {debug_acc_portfolio} in combined data")
                    self.log_progress(f"🔍 DEBUG [EPS-BT MERGE]: Sample data: {debug_combined_check[['accounting portfolio', 'cost or revenue element', 'ratio', 'BT sum']].head(3).to_dict('records')}")
                else:
                    self.log_progress(f"🔍 DEBUG [EPS-BT MERGE]: {debug_acc_portfolio} NOT found in combined EPS-BT data")
            
            # Step 3: Process SLPD data with multithreading
            slpd_data = pd.DataFrame()

            # Check both self.slpd_file and iteration SLPD_file
            self.log_progress(f"🔍 DEBUG: self.slpd_file = {self.slpd_file}")
            self.log_progress(f"🔍 DEBUG: iterations[2]['SLPD_file'] = {self.iterations[2].get('SLPD_file', 'KEY NOT FOUND')}")
            

            if self.slpd_file:
                self.log_progress("📊 Step 3: Processing SLPD Data...")
                
                valid_acc_portfolios = get_valid_accounting_portfolios_from_eps_bt(combined, combined)
                
                # IMPORTANT: Filter valid_acc_portfolios to only include ACC_ portfolios
                acc_only_valid_portfolios = set()
                for portfolio in valid_acc_portfolios:
                    if portfolio and str(portfolio).startswith('ACC_'):
                        acc_only_valid_portfolios.add(portfolio)
                
                #self.log_progress(f"🔍 Filtered valid portfolios to ACC_ only: {len(acc_only_valid_portfolios)} portfolios")


                # Always use multithreaded SLPD processing
                self.log_progress(f"🚀 Using optimized SLPD processing")
                self.log_progress(f"🔍 DEBUG: complete_portfolio_mapping has {len(complete_portfolio_mapping)} entries")
                
                # Let's add a debug version with more detailed logging
                from optimized_slpd import detect_file_structure
                
                # READ AND ANALYZE THE SLPD FILE FIRST
                self.log_progress(f"🔍 DEBUG: Reading SLPD file: {self.slpd_file}")
                try:
                    delimiter, header_row, file_type = detect_file_structure(self.slpd_file)
                    self.log_progress(f"🔍 DEBUG: File structure - delimiter='{delimiter}', header_row={header_row}, type={file_type}")
                    
                    if file_type == 'excel':
                        xl_file = pd.ExcelFile(self.slpd_file)
                        if 'SLPD' in xl_file.sheet_names:
                            slpd_df = pd.read_excel(self.slpd_file, sheet_name='SLPD', header=header_row)
                        else:
                            slpd_sheet = next((s for s in xl_file.sheet_names if 'SLPD' in s.upper()), xl_file.sheet_names[0])
                            slpd_df = pd.read_excel(self.slpd_file, sheet_name=slpd_sheet, header=header_row)
                    
                    slpd_df.columns = [col.strip() for col in slpd_df.columns]
                    self.log_progress(f"🔍 DEBUG: Initial SLPD data loaded: {len(slpd_df)} rows, {len(slpd_df.columns)} columns")
                    
                    # Check for required columns
                    amount_col = None
                    portfolio_col = None
                    cost_element_col = None
                    gl_description_col = None
                    
                    for col in slpd_df.columns:
                        col_str = str(col).lower()
                        if "amount in functional currency" in col_str:
                            amount_col = col
                        elif "contract/portfolio" in col_str or "contract portfolio" in col_str:
                            portfolio_col = col
                        elif col_str == "cost or revenue element":
                            cost_element_col = col
                        elif "description g/l account" in col_str:
                            gl_description_col = col
                    
                    self.log_progress(f"🔍 DEBUG: Found columns - amount:{amount_col}, portfolio:{portfolio_col}, cost_element:{cost_element_col}, gl_description:{gl_description_col}")
                    
                    if all([amount_col, portfolio_col, cost_element_col, gl_description_col]):
                        # Extract and clean data
                        slpd_clean = slpd_df[[portfolio_col, cost_element_col, amount_col, gl_description_col]].dropna()
                        slpd_clean.columns = ['Portfolio', 'cost or revenue element', 'Amount', 'GL_Description']
                        
                        self.log_progress(f"🔍 DEBUG: After dropna: {len(slpd_clean)} rows")
                        
                        # Check portfolio distribution
                        acc_count = slpd_clean['Portfolio'].str.startswith('ACC_').sum()
                        act_count = slpd_clean['Portfolio'].str.startswith('ACT_').sum()
                        other_count = len(slpd_clean) - acc_count - act_count
                        self.log_progress(f"🔍 DEBUG: Portfolio distribution - ACC_: {acc_count}, ACT_: {act_count}, Other: {other_count}")
                        
                        # Check GL Description distribution
                        gl_counts = slpd_clean['GL_Description'].value_counts()
                        self.log_progress(f"🔍 DEBUG: GL Description counts:")
                        for gl_desc, count in gl_counts.head(10).items():
                            self.log_progress(f"  {gl_desc}: {count}")
                        
                        # Check CRE distribution
                        cre_counts = slpd_clean['cost or revenue element'].value_counts()
                        self.log_progress(f"🔍 DEBUG: CRE counts:")
                        for cre, count in cre_counts.head(10).items():
                            self.log_progress(f"  {cre}: {count}")
                    else:
                        self.log_progress(f"❌ DEBUG: Missing required columns")
                        
                except Exception as e:
                    self.log_progress(f"❌ DEBUG: Error analyzing SLPD file: {e}")
                
                # NOW CALL THE ACTUAL PROCESSING
                slpd_data = process_slpd_sheet_multithreaded(
                    self.slpd_file,
                    complete_portfolio_mapping,
                    None,
                    num_threads=self.thread_count_var.get(),
                    eps_max_year=eps_max_year
                )
                
                self.log_progress(f"🔍 DEBUG: SLPD processing returned {len(slpd_data)} rows")
                
                # Debug the SLPD data immediately after processing
                if len(slpd_data) > 0:
                    slpd_sum = slpd_data['OPENING BALANCE (SLPD)'].sum()
                    slpd_non_zero = (slpd_data['OPENING BALANCE (SLPD)'] != 0).sum()
                    slpd_zero = (slpd_data['OPENING BALANCE (SLPD)'] == 0).sum()
                    self.log_progress(f"🔍 DEBUG: Immediate SLPD check - Sum: {slpd_sum}, Non-zero: {slpd_non_zero}, Zero: {slpd_zero}")
                    
                    # Show first few actual values
                    first_few = slpd_data.head(3)
                    for idx, row in first_few.iterrows():
                        self.log_progress(f"  Immediate: {row['accounting portfolio'][:20]}..., {row['cost or revenue element']}, {row['OPENING BALANCE (SLPD)']}")
                
                if not slpd_data.empty:
                    self.log_progress(f"✅ SLPD processing completed: {len(slpd_data)} rows")
                    
                    # Create comprehensive final dataset with ALL ACC+CRE combinations from SLPD or EPS
                    self.log_progress("\n🔗 Creating comprehensive dataset with all ACC+CRE combinations...")
                    
                    # Get all unique ACC+CRE combinations from both datasets
                    eps_combinations = combined[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
                    slpd_combinations = slpd_data[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
                    all_combinations = pd.concat([eps_combinations, slpd_combinations]).drop_duplicates()
                    
                    self.log_progress(f"📊 Total unique ACC+CRE combinations: {len(all_combinations)} (EPS: {len(eps_combinations)}, SLPD: {len(slpd_combinations)})")
                    
                    # Debug: Check SLPD data columns and sample
                    self.log_progress(f"🔍 DEBUG: SLPD data columns: {list(slpd_data.columns)}")
                    self.log_progress(f"🔍 DEBUG: SLPD data sample:")
                    if len(slpd_data) > 0:
                        sample_slpd = slpd_data.head(5)
                        for idx, row in sample_slpd.iterrows():
                            opening_balance = row.get('OPENING BALANCE (SLPD)', 'NO_OPENING_BALANCE_COL')
                            self.log_progress(f"  Row {idx}: {row['accounting portfolio']}, {row['cost or revenue element']}, {opening_balance}")
                        
                        # Check for zero values
                        zero_values = (slpd_data['OPENING BALANCE (SLPD)'] == 0).sum()
                        non_zero_values = (slpd_data['OPENING BALANCE (SLPD)'] != 0).sum()
                        total_sum = slpd_data['OPENING BALANCE (SLPD)'].sum()
                        self.log_progress(f"🔍 DEBUG: SLPD value analysis - Zero: {zero_values}, Non-zero: {non_zero_values}, Total sum: {total_sum}")
                        
                        # Show statistics
                        self.log_progress(f"🔍 DEBUG: SLPD value stats - Min: {slpd_data['OPENING BALANCE (SLPD)'].min()}, Max: {slpd_data['OPENING BALANCE (SLPD)'].max()}")
                        
                        # Show actual values for debugging
                        non_zero_sample = slpd_data[slpd_data['OPENING BALANCE (SLPD)'] != 0].head(5)
                        if len(non_zero_sample) > 0:
                            self.log_progress(f"🔍 DEBUG: Non-zero SLPD values sample:")
                            for idx, row in non_zero_sample.iterrows():
                                self.log_progress(f"  Non-zero: {row['accounting portfolio']}, {row['cost or revenue element']}, {row['OPENING BALANCE (SLPD)']}")
                        else:
                            self.log_progress(f"🔍 DEBUG: ALL SLPD VALUES ARE ZERO!")
                    
                    # Left merge all combinations with EPS data, then with SLPD data
                    self.log_progress(f"🔍 DEBUG: Before EPS merge - all_combinations: {len(all_combinations)}")
                    final = all_combinations.merge(
                        combined, 
                        on=['accounting portfolio', 'cost or revenue element'], 
                        how='left')
                    self.log_progress(f"🔍 DEBUG: After EPS merge - final: {len(final)}")
                    
                    self.log_progress(f"🔍 DEBUG: Before SLPD merge - final columns: {list(final.columns)}")
                    final = final.merge(
                        slpd_data,
                        on=['accounting portfolio', 'cost or revenue element'], 
                        how='left')
                    self.log_progress(f"🔍 DEBUG: After SLPD merge - final: {len(final)}")
                    self.log_progress(f"🔍 DEBUG: Final columns after SLPD merge: {list(final.columns)}")
                    
                    # Check if OPENING BALANCE column exists and has data
                    if 'OPENING BALANCE (SLPD)' in final.columns:
                        non_null_slpd = final['OPENING BALANCE (SLPD)'].notna().sum()
                        self.log_progress(f"🔍 DEBUG: Non-null OPENING BALANCE values: {non_null_slpd}")
                        if non_null_slpd > 0:
                            slpd_sample = final[final['OPENING BALANCE (SLPD)'].notna()].head(3)
                            for idx, row in slpd_sample.iterrows():
                                self.log_progress(f"  SLPD merged: {row['accounting portfolio']}, {row['cost or revenue element']}, {row['OPENING BALANCE (SLPD)']}")
                    else:
                        self.log_progress(f"🔍 DEBUG: OPENING BALANCE (SLPD) column missing after merge")
                    
                    # Fill missing values with appropriate defaults (but preserve SLPD values)
                    numeric_cols_to_fill = ['current deferral rate', 'total deferral rate', 'BT sum']
                    for col in numeric_cols_to_fill:
                        if col in final.columns:
                            final[col] = final[col].fillna(0)
                    
                    # # Only fill OPENING BALANCE where there's genuinely no SLPD data (preserve existing values)
                    # if 'OPENING BALANCE (SLPD)' in final.columns:
                    #     final['OPENING BALANCE (SLPD)'] = final['OPENING BALANCE (SLPD)'].fillna(0)
                    
                    # Fill missing key_date with most recent date from dataset
                    if 'key_date' in final.columns and 'key_date' in combined.columns:
                        most_recent_date = combined['key_date'].max()
                        final['key_date'] = final['key_date'].fillna(most_recent_date)
                    
                    # Coverage analysis
                    if self.include_coverage_var.get():
                        self.log_progress("\n🔍 SLPD Coverage Analysis:")
                        coverage_stats = check_slpd_coverage(final, slpd_data)
                        self.log_progress(f"  Coverage: {coverage_stats['coverage_percentage']:.1f}%")
                        self.log_progress(f"  Matched: {coverage_stats['matched']} combinations")
                        self.log_progress(f"  Missing: {coverage_stats['missing_in_slpd']} combinations\n")
                else:
                    self.log_progress("⚠️  No SLPD data processed\n")
                    final = combined.copy()
                    final['OPENING BALANCE (SLPD)'] = 0  # Fill with 0 instead of None
                    coverage_stats = {}
            else:
                self.log_progress("⚠️  No SLPD file provided, skipping SLPD processing\n")
                final = combined.copy()
                final['OPENING BALANCE (SLPD)'] = 0  # Fill with 0 instead of None
                coverage_stats = {}


            # NEW: Step 3.5: Portfolio-Level Analysis...
            self.log_progress("\n🔍 Step 3.5: Portfolio-Level Analysis...")

