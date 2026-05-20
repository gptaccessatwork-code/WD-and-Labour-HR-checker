import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox
from excel_automator import ExcelAutomator
import threading


class MainGUI:
    def __init__(self):
        # Set up CustomTkinter theme
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")
        
        # Create main window
        self.root = ctk.CTk()
        self.root.title("Work Definition Checker")
        self.root.geometry("700x600")
        
        # Initialize automator
        self.automator = ExcelAutomator()
        
        # Create UI
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame
        main_frame = ctk.CTkFrame(self.root)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Banner with branding
        banner_frame = ctk.CTkFrame(main_frame, height=60)
        banner_frame.pack(fill="x", pady=(0, 20))
        
        branding_label = ctk.CTkLabel(
            banner_frame,
            text="Made by Sankar | v1.0",
            font=("Segoe UI", 12),
            text_color="#666666"
        )
        branding_label.pack(pady=15)
        
        # Title
        title_label = ctk.CTkLabel(
            main_frame,
            text="Work Definition & Labour Hour Checker",
            font=("Segoe UI", 20, "bold")
        )
        title_label.pack(pady=(0, 20))
        
        # Execute button
        self.execute_button = ctk.CTkButton(
            main_frame,
            text="Execute Automation",
            font=("Segoe UI", 14, "bold"),
            height=50,
            command=self.execute_automation
        )
        self.execute_button.pack(pady=(0, 20), fill="x")
        
        # Progress status
        self.progress_label = ctk.CTkLabel(
            main_frame,
            text="Status: Ready",
            font=("Segoe UI", 12),
            anchor="w"
        )
        self.progress_label.pack(fill="x", pady=(0, 10))
        
        # Progress bar
        self.progress_bar = ctk.CTkProgressBar(main_frame)
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", pady=(0, 20))
        
        # Log widget
        log_frame = ctk.CTkFrame(main_frame)
        log_frame.pack(fill="both", expand=True)
        
        log_label = ctk.CTkLabel(
            log_frame,
            text="Processing Log",
            font=("Segoe UI", 12, "bold"),
            anchor="w"
        )
        log_label.pack(fill="x", padx=10, pady=(10, 5))
        
        self.log_text = ctk.CTkTextbox(
            log_frame,
            font=("Consolas", 10)
        )
        self.log_text.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        
        # Configure log tags for coloring
        self.log_text.tag_config("info", foreground="#0066cc")
        self.log_text.tag_config("success", foreground="#009900")
        self.log_text.tag_config("error", foreground="#cc0000")
        self.log_text.tag_config("warning", foreground="#cc6600")
        
    def log_message(self, message, tag="info"):
        """Add message to log widget"""
        self.log_text.insert("end", message + "\n", tag)
        self.log_text.see("end")
        self.root.update_idletasks()
        
    def update_progress(self, value, text):
        """Update progress bar and label"""
        self.progress_bar.set(value)
        self.progress_label.configure(text=f"Status: {text}")
        self.root.update_idletasks()
        
    def execute_automation(self):
        """Execute the automation in a separate thread"""
        # Disable button during execution
        self.execute_button.configure(state="disabled")
        self.log_text.delete("1.0", "end")
        
        # Start automation thread
        thread = threading.Thread(target=self.run_automation)
        thread.daemon = True
        thread.start()
        
    def run_automation(self):
        """Run the automation process"""
        try:
            # Step 1: Check input file
            self.log_message("Step 1: Checking for input file...", "info")
            file_exists, input_file = self.automator.check_input_file()
            
            if not file_exists:
                self.log_message(f"Input file '{input_file}' was not found and has been created.", "warning")
                self.log_message("Please paste your part numbers into Column A of this file, save it, and relaunch the program.", "warning")
                messagebox.showwarning(
                    "Input File Created",
                    f"Input file '{input_file}' was not found and has been created.\n\nPlease paste your part numbers into Column A of this file, save it, and relaunch the program."
                )
                self.root.quit()
                return
            
            self.log_message(f"Input file found: {input_file}", "success")
            
            # Step 2: Read part numbers
            self.log_message("Step 2: Reading part numbers from input file...", "info")
            part_numbers = self.automator.read_part_numbers(input_file)
            
            if not part_numbers:
                self.log_message("No part numbers found in input file.", "error")
                messagebox.showerror("Error", "No part numbers found in input file. Please add part numbers to Column A.")
                self.enable_button()
                return
            
            self.log_message(f"Found {len(part_numbers)} part numbers to process.", "success")
            
            # Step 3: Connect to Excel
            self.log_message("Step 3: Connecting to Excel...", "info")
            success, msg = self.automator.connect_to_excel()
            
            if not success:
                self.log_message(msg, "error")
                messagebox.showerror("Excel Error", msg)
                self.enable_button()
                return
            
            self.log_message(msg, "success")
            
            # Step 4: Verify workbook
            self.log_message("Step 4: Verifying 'Work Definitions.xlsx' workbook...", "info")
            success, msg = self.automator.verify_workbook()
            
            if not success:
                self.log_message(msg, "error")
                messagebox.showerror("Workbook Error", msg)
                self.enable_button()
                return
            
            self.log_message(msg, "success")
            
            # Step 5: Verify active sheet
            self.log_message("Step 5: Verifying active sheet...", "info")
            success, msg = self.automator.verify_active_sheet()
            
            if not success:
                self.log_message(msg, "error")
                messagebox.showerror("Sheet Error", msg)
                self.enable_button()
                return
            
            self.log_message(msg, "success")
            
            # Step 6: Process part numbers
            self.log_message("Step 6: Processing part numbers...", "info")
            results = []
            total = len(part_numbers)
            
            for idx, part_number in enumerate(part_numbers, 1):
                progress = idx / total
                self.update_progress(progress, f"Processing {idx}/{total}: {part_number}")
                self.log_message(f"[{idx}/{total}] Processing: {part_number}", "info")
                
                def callback(msg):
                    self.log_message(f"  → {msg}", "info")
                
                success, msg, status, labor_hours = self.automator.process_part_number(part_number, callback)
                
                if success:
                    results.append({
                        'part_number': part_number,
                        'status': status,
                        'labor_hours': labor_hours
                    })
                    self.log_message(f"  ✓ {status} - Labor Hours: {labor_hours}", "success")
                else:
                    self.log_message(f"  ✗ Error: {msg}", "error")
                    results.append({
                        'part_number': part_number,
                        'status': 'Error',
                        'labor_hours': 'N/A'
                    })
            
            # Step 7: Save results
            self.log_message("Step 7: Saving results...", "info")
            output_file = self.automator.save_results(results)
            self.log_message(f"Results saved to: {output_file}", "success")
            
            # Final update
            self.update_progress(1.0, "Completed")
            self.log_message("=" * 50, "info")
            self.log_message("Automation completed successfully!", "success")
            self.log_message(f"Total processed: {len(part_numbers)}", "info")
            self.log_message(f"Results saved to: {output_file}", "info")
            
            messagebox.showinfo(
                "Success",
                f"Automation completed successfully!\n\nTotal processed: {len(part_numbers)}\nResults saved to: {output_file}"
            )
            
        except Exception as e:
            self.log_message(f"Critical error: {str(e)}", "error")
            messagebox.showerror("Critical Error", f"An unexpected error occurred:\n\n{str(e)}")
        finally:
            self.automator.cleanup()
            self.enable_button()
            
    def enable_button(self):
        """Re-enable the execute button"""
        self.execute_button.configure(state="normal")
        
    def run(self):
        """Start the GUI application"""
        self.root.mainloop()


if __name__ == "__main__":
    app = MainGUI()
    app.run()
