import win32com.client
import win32gui
import win32con
import time
import openpyxl
from datetime import datetime
import os
import pythoncom
import xlwings as xw
import pyautogui


class ExcelAutomator:
    def __init__(self):
        self.excel_app = None
        self.workbook = None
        self.worksheet = None
        self.xw_wb = None
        self.xw_ws = None

    def check_input_file(self):
        """Check for PartNumbers_Input.xlsx, create if missing"""
        input_file = "PartNumbers_Input.xlsx"
        
        if not os.path.exists(input_file):
            # Create the input file with header
            wb = openpyxl.Workbook()
            ws = wb.active
            ws['A1'] = "Part Numbers to Check"
            wb.save(input_file)
            wb.close()
            return False, input_file
        return True, input_file

    def read_part_numbers(self, input_file):
        """Read part numbers from Column A of input file"""
        wb = openpyxl.load_workbook(input_file)
        ws = wb.active
        
        part_numbers = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and str(row[0]).strip():
                part_numbers.append(str(row[0]).strip())
        
        wb.close()
        return part_numbers

    def connect_to_excel(self):
        """Connect to active Excel instance using xlwings"""
        try:
            # Use xlwings to find the workbook
            self.xw_wb = self.get_open_wb_by_name("Work Definitions.xlsx")
            if self.xw_wb:
                self.xw_ws = self.xw_wb.sheets["Operation Resources"]
                return True, "Connected to Excel successfully via xlwings"
            else:
                return False, "Could not find 'Work Definitions.xlsx'. Please close ALL Excel instances and open only 'Work Definitions.xlsx', then try again."
        except Exception as e:
            return False, f"Excel is not open. Please open 'Work Definitions.xlsx first. Error: {str(e)}"

    def get_open_wb_by_name(self, name: str):
        """Find open workbook by name using xlwings"""
        name = name.lower()
        for app in xw.apps:
            for wb in app.books:
                if wb.name.lower() == name:
                    return wb
        return None

    def verify_workbook(self):
        """Verify 'Work Definitions.xlsx' is open - now using xlwings"""
        if self.xw_wb:
            return True, "Found 'Work Definitions.xlsx' via xlwings"
        return False, "'Work Definitions.xlsx' not found"

    def verify_active_sheet(self):
        """Verify active sheet is 'Operation Resources' - now using xlwings"""
        try:
            if self.xw_ws and self.xw_ws.name == "Operation Resources":
                return True, "Active sheet is 'Operation Resources'"
            else:
                return False, f"Active sheet is '{self.xw_ws.name}'. Please switch to 'Operation Resources' sheet."
        except Exception as e:
            return False, f"Error verifying active sheet: {str(e)}"

    def focus_excel_window(self, wb_name: str):
        """Focus the Excel window using win32gui"""
        target = os.path.splitext(wb_name)[0].lower()
        hwnd = None

        def enum_handler(h, _):
            nonlocal hwnd
            if win32gui.IsWindowVisible(h):
                title = win32gui.GetWindowText(h)
                if target in title.lower():
                    hwnd = h

        win32gui.EnumWindows(enum_handler, None)
        if not hwnd:
            return False

        try:
            placement = win32gui.GetWindowPlacement(hwnd)
            show_cmd = placement[1]
            if show_cmd == win32con.SW_SHOWMINIMIZED:
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                time.sleep(0.08)
        except Exception:
            pass

        try:
            win32gui.SetForegroundWindow(hwnd)
            time.sleep(0.05)
            return True
        except Exception:
            pass

        return False


    def click_search_button(self):
        """Click the Search button under 'Manage Work Definitions' tab using pyautogui"""
        try:
            # Focus Excel window first
            self.focus_excel_window("Work Definitions.xlsx")
            time.sleep(0.5)
            
            # Use pyautogui to trigger ribbon: ALT+Y+2, then Y+2 for Search
            pyautogui.hotkey('alt', 'y', '2', interval=0.5)
            time.sleep(0.15)
            pyautogui.press(['y', '2'], interval=0.5)
            time.sleep(0.3)
            
            return True, "Search button clicked via pyautogui"
        except Exception as e:
            return False, f"Failed to click Search button: {str(e)}"

    def wait_until_cell_contains(self, ws, cell: str, expected_substring: str, timeout: int = 60, poll_interval: float = 0.5):
        """Wait until a cell contains a specific substring"""
        end_time = time.time() + timeout
        needle = (expected_substring or "").strip().lower()
        while time.time() < end_time:
            try:
                val = str(ws.range(cell).value or "").strip()
                if needle in val.lower():
                    return True
            except Exception as e:
                pass
            time.sleep(poll_interval)
        return False

    def wait_for_cell_stabilize(self, ws, cell: str, timeout: int = 30, poll_interval: float = 0.3, stable_count: int = 3):
        """Wait until a cell value stabilizes (stops changing)"""
        end_time = time.time() + timeout
        previous_values = []
        
        while time.time() < end_time:
            try:
                current_value = ws.range(cell).value
                previous_values.append(current_value)
                
                # Keep only the last N values
                if len(previous_values) > stable_count:
                    previous_values.pop(0)
                
                # Check if the last N values are the same
                if len(previous_values) == stable_count:
                    if all(v == previous_values[0] for v in previous_values):
                        return True
            except Exception as e:
                pass
            time.sleep(poll_interval)
        
        return False

    def process_part_number(self, part_number, callback=None):
        """Process a single part number through the automation flow"""
        try:
            # Step 1: Write part number to cell D8 using xlwings
            self.xw_ws.range("D8").value = part_number
            
            if callback:
                callback(f"Written '{part_number}' to cell D8")
            
            # Step 2: Click Search button
            success, msg = self.click_search_button()
            if not success:
                return False, msg, None, None
            
            if callback:
                callback(f"Clicked Search button for '{part_number}'")
            
            # Step 3: Wait for search to complete (wait for D8 to contain the part number)
            if callback:
                callback("Waiting for search to complete...")
            
            search_complete = self.wait_until_cell_contains(self.xw_ws, "D8", part_number, timeout=120)
            
            if not search_complete:
                return False, "Timeout waiting for search to complete", None, None
            
            if callback:
                callback("Search completed")
            
            # Step 4: Wait additional time for L7 to stabilize and load
            # This prevents false negatives when processing many parts quickly
            if callback:
                callback("Waiting for L7 to stabilize...")
            
            time.sleep(1.5)  # Give extra time for L7 to populate
            
            # Step 5: Wait for L7 to stabilize (check if value stops changing)
            l7_stable = self.wait_for_cell_stabilize(self.xw_ws, "L7", timeout=30, poll_interval=0.3)
            
            if not l7_stable:
                if callback:
                    callback("L7 did not stabilize, reading current value...")
            
            # Step 6: Read value from cell L7 using xlwings
            l7_value = self.xw_ws.range("L7").value
            
            # Step 7: Evaluate the result
            if l7_value == 0 or l7_value is None:
                status = "No WD"
                labor_hours = 0
            else:
                status = "Has WD"
                labor_hours = float(l7_value)
            
            if callback:
                callback(f"Result: {status}, Labor Hours: {labor_hours}")
            
            return True, "Success", status, labor_hours
            
        except Exception as e:
            return False, f"Error processing part number: {str(e)}", None, None

    def save_results(self, results):
        """Save results to Work_Definition_Results.xlsx"""
        output_file = "Work_Definition_Results.xlsx"
        
        # Append timestamp if file exists
        if os.path.exists(output_file):
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file = f"Work_Definition_Results_{timestamp}.xlsx"
        
        # Create new workbook with results
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Results"
        
        # Add headers
        ws['A1'] = "Part Number"
        ws['B1'] = "Status"
        ws['C1'] = "Labor Hours"
        
        # Add data
        for idx, result in enumerate(results, start=2):
            ws[f'A{idx}'] = result['part_number']
            ws[f'B{idx}'] = result['status']
            ws[f'C{idx}'] = result['labor_hours']
        
        # Save
        wb.save(output_file)
        wb.close()
        
        return output_file

    def cleanup(self):
        """Clean up COM objects"""
        try:
            if self.worksheet:
                self.worksheet = None
            if self.workbook:
                self.workbook = None
            if self.excel_app:
                self.excel_app = None
            pythoncom.CoUninitialize()
        except:
            pass
