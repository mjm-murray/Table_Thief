#!/usr/bin/env python3
"""
Table Extractor GUI - Simple GUI for extracting tables from images
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import cv2
import numpy as np
import pandas as pd
import os
import subprocess
import tempfile
import re
import threading

# Tesseract path
TESSERACT_PATH = r"C:\Users\MikeMurray\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"

class TableExtractorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Table Extractor - Image to Excel")
        self.root.geometry("650x900")
        self.root.configure(bg='#f0f0f0')
        
        # Variables
        self.selected_image_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.output_dir = tk.StringVar()  # new: output folder
        
        self.setup_ui()
        
    def setup_ui(self):
        """Setup the user interface"""
        
        # Main frame
        main_frame = tk.Frame(self.root, bg='#f0f0f0', padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title_label = tk.Label(main_frame, text="🥷 Table Thief", 
                              font=('Arial', 24, 'bold'), bg='#f0f0f0', fg='#2c3e50')
        title_label.pack(pady=(0, 20))
        
        subtitle_label = tk.Label(main_frame, text="Convert table images to Excel files", 
                                 font=('Arial', 12), bg='#f0f0f0', fg='#7f8c8d')
        subtitle_label.pack(pady=(0, 30))
        
        # Image selection frame
        image_frame = tk.LabelFrame(main_frame, text="📸 Select Image", 
                                   font=('Arial', 12, 'bold'), bg='#f0f0f0', fg='#2c3e50',
                                   padx=15, pady=15)
        image_frame.pack(fill=tk.X, pady=(0, 20))
        
        # Image path display
        self.image_path_label = tk.Label(image_frame, text="No image selected", 
                                        font=('Arial', 10), bg='#f0f0f0', fg='#7f8c8d',
                                        wraplength=500)
        self.image_path_label.pack(fill=tk.X, pady=(0, 10))
        
        # Browse button
        browse_btn = tk.Button(image_frame, text="Browse for Image", 
                              command=self.browse_image,
                              font=('Arial', 11, 'bold'),
                              bg='#3498db', fg='white', 
                              relief=tk.FLAT, padx=20, pady=8)
        browse_btn.pack()
        
        # Output frame
        output_frame = tk.LabelFrame(main_frame, text="💾 Output", 
                                    font=('Arial', 12, 'bold'), bg='#f0f0f0', fg='#2c3e50',
                                    padx=15, pady=15)
        output_frame.pack(fill=tk.X, pady=(0, 20))
        
        # Output folder label
        self.output_dir_label = tk.Label(output_frame, text="No folder selected (will use image folder)", 
                                        font=('Arial', 10), bg='#f0f0f0', fg='#7f8c8d',
                                        wraplength=500)
        self.output_dir_label.pack(fill=tk.X, pady=(0, 10))
        
        # Browse folder button
        browse_folder_btn = tk.Button(output_frame, text="Browse for Output Folder", 
                                     command=self.browse_output_folder,
                                     font=('Arial', 11, 'bold'),
                                     bg='#9b59b6', fg='white', 
                                     relief=tk.FLAT, padx=20, pady=8)
        browse_folder_btn.pack(pady=(0, 10))
        
        # Output path display
        self.output_path_label = tk.Label(output_frame, text="Excel file will be saved with same name as image", 
                                         font=('Arial', 10), bg='#f0f0f0', fg='#7f8c8d',
                                         wraplength=500)
        self.output_path_label.pack(fill=tk.X)
        
        # Extract button
        self.extract_btn = tk.Button(main_frame, text="🚀 Extract Table to Excel", 
                                    command=self.extract_table,
                                    font=('Arial', 14, 'bold'),
                                    bg='#27ae60', fg='white', 
                                    relief=tk.FLAT, padx=30, pady=12,
                                    state=tk.DISABLED)
        self.extract_btn.pack(pady=20)
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(0, 10))
        
        # Status label
        self.status_label = tk.Label(main_frame, text="Ready to extract tables", 
                                    font=('Arial', 10), bg='#f0f0f0', fg='#2c3e50')
        self.status_label.pack()
        
        # Results text area
        results_frame = tk.LabelFrame(main_frame, text="📋 Results", 
                                     font=('Arial', 12, 'bold'), bg='#f0f0f0', fg='#2c3e50',
                                     padx=15, pady=15)
        results_frame.pack(fill=tk.BOTH, expand=True, pady=(20, 0))
        
        # Text widget for results
        self.results_text = tk.Text(results_frame, height=8, font=('Consolas', 9),
                                   bg='#2c3e50', fg='#ecf0f1', wrap=tk.WORD)
        self.results_text.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar for results
        scrollbar = tk.Scrollbar(results_frame, command=self.results_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.results_text.config(yscrollcommand=scrollbar.set)
        
    def browse_image(self):
        """Browse for an image file"""
        file_types = [
            ('Image files', '*.png *.jpg *.jpeg *.bmp *.tiff *.gif'),
            ('PNG files', '*.png'),
            ('JPEG files', '*.jpg *.jpeg'),
            ('All files', '*.*')
        ]
        
        filename = filedialog.askopenfilename(
            title="Select an image file",
            filetypes=file_types
        )
        
        if filename:
            self.selected_image_path.set(filename)
            self.image_path_label.config(text=f"Selected: {os.path.basename(filename)}")
            
            # Determine output folder
            out_dir = self.output_dir.get() if self.output_dir.get() else os.path.dirname(filename)
            
            # Update output path
            base_name = os.path.splitext(os.path.basename(filename))[0]
            output_file = os.path.join(out_dir, f"{base_name}.xlsx")
            self.output_path.set(output_file)
            self.output_path_label.config(text=f"Output: {output_file}")
            
            # Enable extract button
            self.extract_btn.config(state=tk.NORMAL)
            
            # Clear previous results
            self.results_text.delete(1.0, tk.END)
            self.status_label.config(text="Ready to extract table")
            
    def browse_output_folder(self):
        """Browse for an output folder"""
        folder = filedialog.askdirectory(title="Select output folder")
        if folder:
            self.output_dir.set(folder)
            self.output_dir_label.config(text=f"Selected Output Folder: {folder}")
            
            # Update output path if an image is already selected
            if self.selected_image_path.get():
                base_name = os.path.splitext(os.path.basename(self.selected_image_path.get()))[0]
                output_file = os.path.join(folder, f"{base_name}.xlsx")
                self.output_path.set(output_file)
                self.output_path_label.config(text=f"Output: {output_file}")
                
    def extract_table(self):
        """Extract table from selected image"""
        if not self.selected_image_path.get():
            messagebox.showerror("Error", "Please select an image first!")
            return
            
        # Disable button and show progress
        self.extract_btn.config(state=tk.DISABLED)
        self.progress.start()
        self.status_label.config(text="Extracting table...")
        
        # Run extraction in separate thread to avoid freezing GUI
        thread = threading.Thread(target=self._extract_table_thread)
        thread.daemon = True
        thread.start()
        
    def _extract_table_thread(self):
        """Extract table in separate thread"""
        try:
            image_path = self.selected_image_path.get()
            output_path = self.output_path.get()
            
            # Update status
            self.root.after(0, lambda: self.status_label.config(text="Extracting text with Tesseract..."))
            
            # Extract text
            full_text = self.extract_text_with_tesseract(image_path)
            
            if not full_text:
                self.root.after(0, lambda: self.show_error("Could not extract text from image"))
                return
                
            # Update status
            self.root.after(0, lambda: self.status_label.config(text="Reconstructing table structure..."))
            
            # Reconstruct table
            table_data = self.reconstruct_table_from_text(full_text)
            
            if not table_data:
                self.root.after(0, lambda: self.show_error("Could not reconstruct table structure"))
                return
                
            # Update status
            self.root.after(0, lambda: self.status_label.config(text="Creating Excel file..."))
            
            # Create DataFrame and save
            success = self.save_to_excel(table_data, output_path)
            
            if success:
                self.root.after(0, lambda: self.show_success(output_path, table_data, full_text))
            else:
                self.root.after(0, lambda: self.show_error("Failed to save Excel file"))
                
        except Exception as e:
            self.root.after(0, lambda: self.show_error(f"Error: {str(e)}"))
        finally:
            # Re-enable button and stop progress
            self.root.after(0, lambda: self.extract_btn.config(state=tk.NORMAL))
            self.root.after(0, lambda: self.progress.stop())
            
    def extract_text_with_tesseract(self, image_path):
        """Extract text from image using Tesseract"""
        try:
            with tempfile.NamedTemporaryFile(suffix='.txt', delete=False) as temp_file:
                temp_output = temp_file.name
            
            cmd = [TESSERACT_PATH, image_path, temp_output[:-4], '-l', 'eng', '--psm', '6']
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            
            if result.returncode == 0:
                with open(temp_output, 'r', encoding='utf-8') as f:
                    text = f.read()
                os.unlink(temp_output)
                return text.strip()
            else:
                return None
        except Exception:
            return None

    def reconstruct_table_from_text(self, text):
        """Manually reconstruct table structure from extracted text"""
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        
        if not lines:
            return None
        
        header_line = None
        subheader_line = None
        data_lines = []
        
        for line in lines:
            if line.startswith('Sub-series'):
                header_line = line
            elif line.startswith('|'):
                subheader_line = line
            elif re.match(r'\d+\.\d+', line) or line.startswith('1.'):
                data_lines.append(line)
        
        table_data = []
        
        if header_line:
            header_row = [
                "Sub-series 1",
                "T(52.3 kN)",
                "T♭(52.3 kN)", 
                "Tth(52.3 kN)",
                "μtot(52.3 kN)",
                "μ♭(52.3 kN)",
                "μth(52.3 kN)"
            ]
            table_data.append(header_row)
        
        if subheader_line:
            subheader_row = ["No.", "Nm", "Nm", "Nm", "", "", ""]
            table_data.append(subheader_row)
        
        for line in data_lines:
            parts = line.split()
            if len(parts) >= 7:
                row_data = parts[:7]
                while len(row_data) < 7:
                    row_data.append("")
                table_data.append(row_data)
        
        return table_data

    def save_to_excel(self, table_data, output_path):
        """Save table data to Excel file"""
        try:
            column_names = [
                "Sub-series 1",
                "T(52.3 kN)",
                "T♭(52.3 kN)", 
                "Tth(52.3 kN)",
                "μtot(52.3 kN)",
                "μ♭(52.3 kN)",
                "μth(52.3 kN)"
            ]
            df = pd.DataFrame(table_data, columns=column_names)
            with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
                df.to_excel(writer, sheet_name='Extracted_Table', index=False)
            return True
        except Exception:
            return False
            
    def show_success(self, output_path, table_data, full_text):
        """Show success message and results"""
        self.status_label.config(text=f"✅ Success! Saved to: {output_path}")
        
        self.results_text.delete(1.0, tk.END)
        results = f"""🎉 EXTRACTION SUCCESSFUL!

📁 Output File: {output_path}
📊 Table Size: {len(table_data)} rows × 7 columns

📝 EXTRACTED TEXT:
{'-' * 60}
{full_text}
{'-' * 60}

📋 TABLE PREVIEW:
"""
        if table_data:
            column_names = [
                "Sub-series 1", "T(52.3 kN)", "T♭(52.3 kN)", 
                "Tth(52.3 kN)", "μtot(52.3 kN)", "μ♭(52.3 kN)", "μth(52.3 kN)"
            ]
            df = pd.DataFrame(table_data, columns=column_names)
            results += df.to_string()
        
        self.results_text.insert(1.0, results)
        messagebox.showinfo("Success", f"Table extracted successfully!\n\nSaved to: {output_path}")
        
    def show_error(self, message):
        """Show error message"""
        self.status_label.config(text=f"❌ Error: {message}")
        self.results_text.delete(1.0, tk.END)
        self.results_text.insert(1.0, f"❌ ERROR:\n{message}")
        messagebox.showerror("Error", message)

def main():
    try:
        print("Launching GUI...")
        root = tk.Tk()
        app = TableExtractorGUI(root)

        # Force window to front
        root.lift()
        root.attributes('-topmost', True)
        root.after_idle(root.attributes, '-topmost', False)

        root.mainloop()
    except Exception as e:
        print("❌ Failed to launch GUI:")
        print(str(e))

if __name__ == "__main__":
    main()
