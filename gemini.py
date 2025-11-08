import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
import subprocess
import sys
from datetime import datetime
import re
import webbrowser

# Try to install missing packages automatically
def install_package(package):
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])
        print(f"Successfully installed {package}")
        return True
    except subprocess.CalledProcessError:
        print(f"Failed to install {package}")
        return False

# Check and install required packages (without torch)
required_packages = {
    'PIL': 'pillow', 
    'googletrans': 'googletrans-py',
    'pandas': 'pandas',
    'openpyxl': 'openpyxl'
}

print("Checking required packages...")
for package, pip_name in required_packages.items():
    try:
        if package == 'PIL':
            from PIL import Image
        elif package == 'googletrans':
            from googletrans import Translator
        else:
            __import__(package)
        print(f"✓ {package} is installed")
    except ImportError:
        print(f"✗ {package} not found. Installing...")
        if install_package(pip_name):
            print(f"✓ Successfully installed {package}")
        else:
            print(f"✗ Failed to install {package}")

# Now import the packages
try:
    from PIL import Image, ImageTk
    from googletrans import Translator
    import pandas as pd
    print("All packages imported successfully!")
except ImportError as e:
    error_msg = f"Failed to import required packages: {e}\n\nPlease install manually:\n"
    for pip_name in required_packages.values():
        error_msg += f"pip install {pip_name}\n"
    messagebox.showerror("Import Error", error_msg)
    sys.exit(1)

class OCRManager:
    def __init__(self):
        self.ocr_method = None
        self.initialize_ocr()
    
    def initialize_ocr(self):
        """Try to initialize OCR with available methods"""
        # Try pytesseract first
        try:
            import pytesseract
            self.ocr_method = "pytesseract"
            print("Using pytesseract for OCR")
            return True
        except ImportError:
            print("pytesseract not available")
        
        # If pytesseract fails, try to install it
        try:
            print("Attempting to install pytesseract...")
            if install_package('pytesseract'):
                import pytesseract
                self.ocr_method = "pytesseract"
                print("Using pytesseract for OCR")
                return True
        except:
            print("Failed to install pytesseract")
        
        # As last resort, use a simple fallback
        self.ocr_method = "fallback"
        print("Using fallback OCR method (limited functionality)")
        return True
    
    def extract_text(self, image_path):
        """Extract text from image using available OCR method"""
        if self.ocr_method == "pytesseract":
            return self._extract_with_pytesseract(image_path)
        else:
            return self._extract_fallback(image_path)
    
    def _extract_with_pytesseract(self, image_path):
        """Extract text using pytesseract"""
        try:
            import pytesseract
            
            # Try to find tesseract executable
            tesseract_paths = [
                r'C:\Program Files\Tesseract-OCR\tesseract.exe',
                r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
                r'C:\Users\{}\AppData\Local\Tesseract-OCR\tesseract.exe'.format(os.getenv('USERNAME')),
                r'C:\Users\{}\AppData\Local\Programs\Tesseract-OCR\tesseract.exe'.format(os.getenv('USERNAME')),
            ]
            
            for path in tesseract_paths:
                if os.path.exists(path):
                    pytesseract.pytesseract.tesseract_cmd = path
                    break
            
            # Open and preprocess image
            image = Image.open(image_path)
            
            # Extract text
            text = pytesseract.image_to_string(image, lang='eng')
            return text
            
        except Exception as e:
            print(f"pytesseract error: {e}")
            # Fallback to simple method
            return self._extract_fallback(image_path)
    
    def _extract_fallback(self, image_path):
        """Fallback method when no OCR is available"""
        messagebox.showwarning(
            "Limited Functionality", 
            "No OCR engine available. Please install Tesseract OCR for full functionality.\n\n"
            "For now, the app will continue but OCR extraction will be limited."
        )
        return "OCR_NOT_AVAILABLE - Please install Tesseract OCR for text extraction"

class InvoiceProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Invoice Processing System")
        self.root.geometry("1100x750")
        
        self.invoice_data = []
        self.current_image = None
        self.ocr_manager = OCRManager()
        self.setup_ui()
        
    def setup_ui(self):
        # Configure style
        style = ttk.Style()
        style.configure('Title.TLabel', font=('Arial', 16, 'bold'))
        style.configure('Status.TLabel', font=('Arial', 10))
        
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title and status bar
        title_frame = ttk.Frame(main_frame)
        title_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        title_label = ttk.Label(title_frame, text="Invoice Processing System", style='Title.TLabel')
        title_label.grid(row=0, column=0, sticky=tk.W)
        
        # OCR status
        ocr_status = f"OCR: {self.ocr_manager.ocr_method}"
        self.status_label = ttk.Label(title_frame, text=ocr_status, style='Status.TLabel')
        self.status_label.grid(row=0, column=1, sticky=tk.E)
        
        # Installation guide button
        ttk.Button(title_frame, text="Install OCR Guide", 
                  command=self.show_installation_guide).grid(row=0, column=2, padx=(10, 0))
        
        # Left panel for file operations
        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        
        # File selection section
        file_frame = ttk.LabelFrame(left_frame, text="File Selection", padding="10")
        file_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N), pady=(0, 10))
        
        self.file_listbox = tk.Listbox(file_frame, height=8, width=45)
        self.file_listbox.grid(row=0, column=0, columnspan=2, padx=(0, 10), sticky=(tk.W, tk.E, tk.N, tk.S))
        self.file_listbox.bind('<<ListboxSelect>>', self.on_file_select)
        
        scrollbar = ttk.Scrollbar(file_frame, orient="vertical", command=self.file_listbox.yview)
        scrollbar.grid(row=0, column=2, sticky=(tk.N, tk.S))
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        
        # Buttons for file operations
        btn_frame = ttk.Frame(file_frame)
        btn_frame.grid(row=0, column=3, sticky=(tk.N, tk.S))
        
        ttk.Button(btn_frame, text="Add Images", 
                  command=self.add_images).pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="Remove Selected", 
                  command=self.remove_selected).pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="Clear All", 
                  command=self.clear_all).pack(fill=tk.X, pady=2)
        
        # Image preview section
        preview_frame = ttk.LabelFrame(left_frame, text="Image Preview", padding="10")
        preview_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        
        # Use tk.Label instead of ttk.Label for preview
        self.preview_label = tk.Label(preview_frame, text="No image selected", 
                                     background='white', relief='solid', width=45, height=12)
        self.preview_label.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Processing section
        process_frame = ttk.LabelFrame(left_frame, text="Processing", padding="10")
        process_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        ttk.Button(process_frame, text="Process Invoices", 
                  command=self.process_invoices).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(process_frame, text="Export to Excel", 
                  command=self.export_to_excel).pack(side=tk.LEFT)
        
        self.progress = ttk.Progressbar(process_frame, mode='indeterminate')
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(20, 0))
        
        # Manual data entry section (for when OCR fails)
        manual_frame = ttk.LabelFrame(left_frame, text="Manual Data Entry", padding="10")
        manual_frame.grid(row=3, column=0, sticky=(tk.W, tk.E), pady=(10, 0))
        
        ttk.Button(manual_frame, text="Add Manual Entry", 
                  command=self.add_manual_entry).pack(fill=tk.X)
        
        # Right panel for results
        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Results section
        results_frame = ttk.LabelFrame(right_frame, text="Extracted Data", padding="10")
        results_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Create treeview for results
        columns = ('Shop Name', 'Invoice Number', 'Invoice Date', 'VAT Number', 
                  'Total Without VAT', 'Total With VAT')
        self.tree = ttk.Treeview(results_frame, columns=columns, show='headings', height=15)
        
        # Define headings
        column_widths = {
            'Shop Name': 150,
            'Invoice Number': 120,
            'Invoice Date': 100,
            'VAT Number': 120,
            'Total Without VAT': 130,
            'Total With VAT': 120
        }
        
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=column_widths[col])
        
        # Add scrollbar to treeview
        tree_scroll = ttk.Scrollbar(results_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        tree_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # Text preview section
        text_frame = ttk.LabelFrame(right_frame, text="Extracted Text Preview", padding="10")
        text_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(10, 0))
        
        self.text_preview = tk.Text(text_frame, height=8, width=80, wrap=tk.WORD)
        text_scroll = ttk.Scrollbar(text_frame, orient="vertical", command=self.text_preview.yview)
        self.text_preview.configure(yscrollcommand=text_scroll.set)
        
        self.text_preview.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        text_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(1, weight=1)
        left_frame.columnconfigure(0, weight=1)
        left_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)
        right_frame.rowconfigure(0, weight=1)
        right_frame.rowconfigure(1, weight=1)
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(0, weight=1)
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)
        file_frame.columnconfigure(0, weight=1)
        file_frame.rowconfigure(0, weight=1)
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)
        
    def show_installation_guide(self):
        """Show OCR installation guide"""
        guide_text = """
To enable full OCR functionality, please install Tesseract OCR:

1. Download Tesseract OCR installer from:
   https://github.com/UB-Mannheim/tesseract/wiki

2. Run the installer as Administrator

3. Restart this application

Alternative: You can manually enter invoice data using the 'Add Manual Entry' button.
        """
        messagebox.showinfo("OCR Installation Guide", guide_text)
        webbrowser.open("https://github.com/UB-Mannheim/tesseract/wiki")
        
    def add_manual_entry(self):
        """Open dialog for manual data entry"""
        dialog = ManualEntryDialog(self.root)
        if dialog.result:
            self.invoice_data.append(dialog.result)
            self.display_results()
            messagebox.showinfo("Success", "Manual entry added successfully!")
    
    def on_file_select(self, event):
        """Show preview of selected image"""
        selected = self.file_listbox.curselection()
        if selected:
            file_path = self.file_listbox.get(selected[0])
            self.show_image_preview(file_path)
    
    def show_image_preview(self, image_path):
        """Display a preview of the selected image"""
        try:
            image = Image.open(image_path)
            # Resize image for preview
            image.thumbnail((250, 250), Image.Resampling.LANCZOS)
            self.current_image = ImageTk.PhotoImage(image)
            self.preview_label.configure(image=self.current_image, text="")
        except Exception as e:
            self.preview_label.configure(image=None, text=f"Error loading image:\n{str(e)}")
    
    def add_images(self):
        files = filedialog.askopenfilenames(
            title="Select Invoice Images",
            filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp *.tiff *.gif")]
        )
        for file in files:
            if file not in self.file_listbox.get(0, tk.END):
                self.file_listbox.insert(tk.END, file)
    
    def remove_selected(self):
        selected = self.file_listbox.curselection()
        for index in selected[::-1]:
            self.file_listbox.delete(index)
        # Clear preview if no files left
        if self.file_listbox.size() == 0:
            self.preview_label.configure(image=None, text="No image selected")
            self.text_preview.delete(1.0, tk.END)
    
    def clear_all(self):
        self.file_listbox.delete(0, tk.END)
        self.invoice_data = []
        self.clear_treeview()
        self.preview_label.configure(image=None, text="No image selected")
        self.text_preview.delete(1.0, tk.END)
    
    def clear_treeview(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
    
    def process_invoices(self):
        if self.file_listbox.size() == 0:
            messagebox.showwarning("Warning", "Please add invoice images first.")
            return
        
        if self.ocr_manager.ocr_method == "fallback":
            result = messagebox.askyesno(
                "OCR Not Available", 
                "Full OCR is not available. You can:\n\n"
                "1. Install Tesseract OCR for automatic text extraction\n"
                "2. Use manual data entry\n"
                "3. Continue with limited functionality\n\n"
                "Continue processing with current setup?"
            )
            if not result:
                return
        
        self.progress.start()
        self.clear_treeview()
        self.invoice_data = []
        self.text_preview.delete(1.0, tk.END)
        
        try:
            total_files = self.file_listbox.size()
            for i in range(total_files):
                file_path = self.file_listbox.get(i)
                self.process_single_invoice(file_path)
                # Update progress
                self.root.update_idletasks()
            
            self.display_results()
            messagebox.showinfo("Success", f"Processed {len(self.invoice_data)} invoices successfully!")
            
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred during processing: {str(e)}")
        finally:
            self.progress.stop()
    
    def process_single_invoice(self, image_path):
        print(f"Processing: {os.path.basename(image_path)}")
        
        # Extract text using OCR
        extracted_text = self.extract_text_from_image(image_path)
        
        # Display extracted text in preview
        self.text_preview.insert(tk.END, f"\n--- {os.path.basename(image_path)} ---\n")
        self.text_preview.insert(tk.END, extracted_text[:1000] + ("..." if len(extracted_text) > 1000 else ""))
        self.text_preview.insert(tk.END, "\n" + "="*50 + "\n")
        self.text_preview.see(tk.END)
        
        # Translate text to English
        translated_text = self.translate_text(extracted_text)
        
        # Parse invoice data
        invoice_info = self.parse_invoice_data(translated_text)
        
        # Add filename to data
        invoice_info['Filename'] = os.path.basename(image_path)
        invoice_info['Original Text'] = extracted_text[:500] + "..." if len(extracted_text) > 500 else extracted_text
        invoice_info['Translated Text'] = translated_text[:500] + "..." if len(translated_text) > 500 else translated_text
        
        self.invoice_data.append(invoice_info)
        print(f"✓ Completed: {os.path.basename(image_path)}")
    
    def extract_text_from_image(self, image_path):
        try:
            # Use OCR manager to extract text
            text = self.ocr_manager.extract_text(image_path)
            return text
        except Exception as e:
            raise Exception(f"Error extracting text from {image_path}: {str(e)}")
    
    def translate_text(self, text):
        try:
            if not text or not text.strip() or "OCR_NOT_AVAILABLE" in text:
                return text
                
            translator = Translator()
            # Split text into chunks if it's too long
            chunks = [text[i:i+4000] for i in range(0, len(text), 4000)]
            translated_chunks = []
            
            for chunk in chunks:
                if chunk.strip():
                    try:
                        translated = translator.translate(chunk, dest='en')
                        translated_chunks.append(translated.text)
                    except Exception as e:
                        print(f"Translation chunk error: {e}")
                        translated_chunks.append(chunk)  # Use original if translation fails
            
            return ' '.join(translated_chunks)
        except Exception as e:
            print(f"Translation error: {e}")
            return text  # Return original text if translation fails
    
    def parse_invoice_data(self, text):
        # Initialize with default values
        data = {
            'Shop Name': 'Not Found',
            'Invoice Number': 'Not Found',
            'Invoice Date': 'Not Found',
            'VAT Number': 'Not Found',
            'Total Without VAT': 'Not Found',
            'Total With VAT': 'Not Found'
        }
        
        if not text or not text.strip() or "OCR_NOT_AVAILABLE" in text:
            return data
            
        lines = text.split('\n')
        
        # Enhanced patterns for different fields
        shop_patterns = [
            r'^(.{5,50}?(company|shop|store|vendor|seller|business|trading|enterprise|corp|inc|ltd).{0,30})$',
            r'(company|shop|store|vendor|seller|business|trading|enterprise)[\s\:]*([^\n]{5,50})',
            r'^([A-Za-z0-9\s&\.\-]{5,50})$'  # Generic business name pattern
        ]
        
        invoice_patterns = [
            r'invoice\s*#?\s*\.?\s*:?\s*([A-Za-z0-9\-_]+)',
            r'invoice\s*no\.?\s*:?\s*([A-Za-z0-9\-_]+)',
            r'inv\.?\s*:?\s*([A-Za-z0-9\-_]+)',
            r'bill\s*#?\s*:?\s*([A-Za-z0-9\-_]+)',
            r'invoice[\s\:]+([A-Za-z0-9\-_]+)'
        ]
        
        date_patterns = [
            r'date\s*:?\s*(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})',
            r'(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})',
            r'issued\s*:?\s*(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})',
            r'invoice\s*date\s*:?\s*(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})'
        ]
        
        vat_patterns = [
            r'vat\s*no\.?\s*:?\s*([A-Za-z0-9\-_]+)',
            r'tax\s*id\s*:?\s*([A-Za-z0-9\-_]+)',
            r'vat\s*:?\s*([A-Za-z0-9\-_]+)',
            r'tax\s*number\s*:?\s*([A-Za-z0-9\-_]+)',
            r'gst\s*:?\s*([A-Za-z0-9\-_]+)',
            r'vat[\s\:]+([A-Za-z0-9\-_]+)'
        ]
        
        amount_patterns = [
            r'(\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{2}))',
            r'[\$\€\£]?\s*(\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{2}))'
        ]
        
        # Shop Name - look in first 10 lines
        for i, line in enumerate(lines[:10]):
            line_stripped = line.strip()
            if len(line_stripped) > 4 and data['Shop Name'] == 'Not Found':
                # Simple heuristic: lines at the top with reasonable length might be shop names
                if not any(keyword in line.lower() for keyword in ['invoice', 'date', 'total', 'vat', 'number', 'amount', 'qty', 'description']):
                    data['Shop Name'] = line_stripped
                    break
        
        # More detailed parsing
        for i, line in enumerate(lines):
            line_lower = line.lower().strip()
            
            # Invoice Number
            if data['Invoice Number'] == 'Not Found':
                for pattern in invoice_patterns:
                    match = re.search(pattern, line_lower, re.IGNORECASE)
                    if match and match.group(1):
                        data['Invoice Number'] = match.group(1).strip()
                        break
            
            # Invoice Date
            if data['Invoice Date'] == 'Not Found':
                for pattern in date_patterns:
                    match = re.search(pattern, line_lower)
                    if match and match.group(1):
                        data['Invoice Date'] = match.group(1).strip()
                        break
            
            # VAT Number
            if data['VAT Number'] == 'Not Found':
                for pattern in vat_patterns:
                    match = re.search(pattern, line_lower, re.IGNORECASE)
                    if match and match.group(1):
                        data['VAT Number'] = match.group(1).strip()
                        break
            
            # Total amounts - look for lines containing "total"
            if 'total' in line_lower:
                # Find all amounts in this line
                amounts = []
                for pattern in amount_patterns:
                    matches = re.findall(pattern, line)
                    amounts.extend(matches)
                
                if amounts:
                    if 'vat' in line_lower or 'tax' in line_lower:
                        data['Total With VAT'] = amounts[-1]  # Usually the last amount
                    elif 'sub' in line_lower or 'before' in line_lower:
                        data['Total Without VAT'] = amounts[-1]
                    else:
                        # If no specific indicator, assume the largest amount is total with VAT
                        try:
                            amounts_float = [float(amount.replace(',', '')) for amount in amounts]
                            if amounts_float:
                                max_amount = max(amounts_float)
                                data['Total With VAT'] = amounts[amounts_float.index(max_amount)]
                        except:
                            if data['Total With VAT'] == 'Not Found':
                                data['Total With VAT'] = amounts[-1]
        
        # If we found total with VAT but not without, try to find subtotal
        if data['Total With VAT'] != 'Not Found' and data['Total Without VAT'] == 'Not Found':
            for i, line in enumerate(lines):
                line_lower = line.lower().strip()
                if any(word in line_lower for word in ['subtotal', 'net amount', 'amount before tax', 'total before']):
                    amounts = []
                    for pattern in amount_patterns:
                        matches = re.findall(pattern, line)
                        amounts.extend(matches)
                    if amounts:
                        data['Total Without VAT'] = amounts[-1]
        
        return data
    
    def display_results(self):
        for invoice in self.invoice_data:
            self.tree.insert('', tk.END, values=(
                invoice['Shop Name'],
                invoice['Invoice Number'],
                invoice['Invoice Date'],
                invoice['VAT Number'],
                invoice['Total Without VAT'],
                invoice['Total With VAT']
            ))
    
    def export_to_excel(self):
        if not self.invoice_data:
            messagebox.showwarning("Warning", "No data to export. Please process invoices first.")
            return
        
        try:
            # Generate default filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            default_filename = f"invoice_data_{timestamp}.xlsx"
            
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Save Excel File As",
                initialfile=default_filename
            )
            
            if filename:
                # Create DataFrame
                df = pd.DataFrame(self.invoice_data)
                
                # Reorder columns for better presentation
                main_columns = ['Shop Name', 'Invoice Number', 'Invoice Date', 
                               'VAT Number', 'Total Without VAT', 'Total With VAT', 'Filename']
                additional_columns = [col for col in df.columns if col not in main_columns]
                columns_order = main_columns + additional_columns
                
                # Only include columns that exist in the dataframe
                columns_order = [col for col in columns_order if col in df.columns]
                df = df[columns_order]
                
                # Export to Excel
                df.to_excel(filename, index=False, engine='openpyxl')
                
                # Show success message with option to open file
                result = messagebox.askyesno(
                    "Export Successful", 
                    f"Data exported to:\n{filename}\n\nWould you like to open the file now?"
                )
                if result:
                    os.startfile(filename)
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export Excel file: {str(e)}")

class ManualEntryDialog:
    def __init__(self, parent):
        self.parent = parent
        self.result = None
        self.create_dialog()
    
    def create_dialog(self):
        dialog = tk.Toplevel(self.parent)
        dialog.title("Manual Invoice Entry")
        dialog.geometry("400x300")
        dialog.transient(self.parent)
        dialog.grab_set()
        
        # Create form
        ttk.Label(dialog, text="Shop Name:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        shop_name = ttk.Entry(dialog, width=30)
        shop_name.grid(row=0, column=1, padx=5, pady=5)
        
        ttk.Label(dialog, text="Invoice Number:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        invoice_number = ttk.Entry(dialog, width=30)
        invoice_number.grid(row=1, column=1, padx=5, pady=5)
        
        ttk.Label(dialog, text="Invoice Date:").grid(row=2, column=0, sticky=tk.W, padx=5, pady=5)
        invoice_date = ttk.Entry(dialog, width=30)
        invoice_date.grid(row=2, column=1, padx=5, pady=5)
        
        ttk.Label(dialog, text="VAT Number:").grid(row=3, column=0, sticky=tk.W, padx=5, pady=5)
        vat_number = ttk.Entry(dialog, width=30)
        vat_number.grid(row=3, column=1, padx=5, pady=5)
        
        ttk.Label(dialog, text="Total Without VAT:").grid(row=4, column=0, sticky=tk.W, padx=5, pady=5)
        total_without_vat = ttk.Entry(dialog, width=30)
        total_without_vat.grid(row=4, column=1, padx=5, pady=5)
        
        ttk.Label(dialog, text="Total With VAT:").grid(row=5, column=0, sticky=tk.W, padx=5, pady=5)
        total_with_vat = ttk.Entry(dialog, width=30)
        total_with_vat.grid(row=5, column=1, padx=5, pady=5)
        
        # Buttons
        btn_frame = ttk.Frame(dialog)
        btn_frame.grid(row=6, column=0, columnspan=2, pady=10)
        
        ttk.Button(btn_frame, text="Save", 
                  command=lambda: self.save_data(
                      shop_name.get(),
                      invoice_number.get(),
                      invoice_date.get(),
                      vat_number.get(),
                      total_without_vat.get(),
                      total_with_vat.get(),
                      dialog
                  )).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(btn_frame, text="Cancel", 
                  command=dialog.destroy).pack(side=tk.LEFT, padx=5)
        
        # Wait for dialog to close
        self.parent.wait_window(dialog)
    
    def save_data(self, shop_name, invoice_number, invoice_date, vat_number, total_without_vat, total_with_vat, dialog):
        if not shop_name:
            messagebox.showwarning("Warning", "Shop Name is required")
            return
        
        self.result = {
            'Shop Name': shop_name or 'Not Provided',
            'Invoice Number': invoice_number or 'Not Provided',
            'Invoice Date': invoice_date or 'Not Provided',
            'VAT Number': vat_number or 'Not Provided',
            'Total Without VAT': total_without_vat or 'Not Provided',
            'Total With VAT': total_with_vat or 'Not Provided',
            'Filename': 'Manual Entry',
            'Original Text': 'Manual Entry',
            'Translated Text': 'Manual Entry'
        }
        dialog.destroy()

def main():
    root = tk.Tk()
    app = InvoiceProcessorApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()