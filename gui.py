# certificate_generator_tool_enhanced.py

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from PIL import Image, ImageDraw, ImageFont, ImageTk
import pandas as pd
import threading

class CertificateGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("Advanced Certificate Generator Tool")
        self.root.geometry("900x800")
        self.root.resizable(True, True)
        
        # Variables
        self.template_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.output_dir = tk.StringVar(value="output_certs")
        self.font_path = tk.StringVar(value="arial.ttf")
        self.font_bold_path = tk.StringVar(value="arialbd.ttf")
        self.export_pdf = tk.BooleanVar(value=True)
        
        # Position variables with better defaults
        self.name_box = tk.StringVar(value="200,400,1000,470")
        self.univ_box = tk.StringVar(value="140,490,1300,550")
        
        # Sample data for preview
        self.preview_name = tk.StringVar(value="John Doe")
        self.preview_college = tk.StringVar(value="Sample University")
        
        # Font size variables
        self.name_max_font = tk.IntVar(value=42)
        self.name_min_font = tk.IntVar(value=24)
        self.univ_max_font = tk.IntVar(value=36)
        self.univ_min_font = tk.IntVar(value=14)
        
        self.setup_ui()
        
    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title
        title_label = ttk.Label(main_frame, text="Advanced Certificate Generator", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # File selection section
        file_frame = ttk.LabelFrame(main_frame, text="File Selection", padding="10")
        file_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Template file
        ttk.Label(file_frame, text="Certificate Template:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(file_frame, textvariable=self.template_path, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(file_frame, text="Browse", command=self.browse_template).grid(row=0, column=2)
        
        # Excel file
        ttk.Label(file_frame, text="Student Data (Excel):").grid(row=1, column=0, sticky=tk.W, pady=(10,0))
        ttk.Entry(file_frame, textvariable=self.excel_path, width=50).grid(row=1, column=1, padx=5, pady=(10,0))
        ttk.Button(file_frame, text="Browse", command=self.browse_excel).grid(row=1, column=2, pady=(10,0))
        
        # Output directory
        ttk.Label(file_frame, text="Output Directory:").grid(row=2, column=0, sticky=tk.W, pady=(10,0))
        ttk.Entry(file_frame, textvariable=self.output_dir, width=50).grid(row=2, column=1, padx=5, pady=(10,0))
        ttk.Button(file_frame, text="Browse", command=self.browse_output).grid(row=2, column=2, pady=(10,0))
        
        # Settings section
        settings_frame = ttk.LabelFrame(main_frame, text="Settings", padding="10")
        settings_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Font settings
        font_frame = ttk.Frame(settings_frame)
        font_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        ttk.Label(font_frame, text="Regular Font:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(font_frame, textvariable=self.font_path, width=30).grid(row=0, column=1, padx=5)
        ttk.Button(font_frame, text="Browse", command=self.browse_font).grid(row=0, column=2, padx=5)
        
        ttk.Label(font_frame, text="Bold Font:").grid(row=0, column=3, sticky=tk.W, padx=(20,0))
        ttk.Entry(font_frame, textvariable=self.font_bold_path, width=30).grid(row=0, column=4, padx=5)
        ttk.Button(font_frame, text="Browse", command=self.browse_bold_font).grid(row=0, column=5, padx=5)
        
        # PDF export
        ttk.Checkbutton(settings_frame, text="Export PDF files", variable=self.export_pdf).grid(row=1, column=0, sticky=tk.W)
        
        # Font size settings
        size_frame = ttk.LabelFrame(settings_frame, text="Font Sizes", padding="10")
        size_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(10,0))
        
        ttk.Label(size_frame, text="Name Max:").grid(row=0, column=0, sticky=tk.W)
        ttk.Spinbox(size_frame, from_=10, to=100, width=8, textvariable=self.name_max_font).grid(row=0, column=1, padx=5)
        
        ttk.Label(size_frame, text="Name Min:").grid(row=0, column=2, sticky=tk.W, padx=(10,0))
        ttk.Spinbox(size_frame, from_=8, to=50, width=8, textvariable=self.name_min_font).grid(row=0, column=3, padx=5)
        
        ttk.Label(size_frame, text="College Max:").grid(row=1, column=0, sticky=tk.W, pady=(5,0))
        ttk.Spinbox(size_frame, from_=10, to=80, width=8, textvariable=self.univ_max_font).grid(row=1, column=1, padx=5, pady=(5,0))
        
        ttk.Label(size_frame, text="College Min:").grid(row=1, column=2, sticky=tk.W, padx=(10,0), pady=(5,0))
        ttk.Spinbox(size_frame, from_=8, to=40, width=8, textvariable=self.univ_min_font).grid(row=1, column=3, padx=5, pady=(5,0))
        
        # Position settings
        pos_frame = ttk.LabelFrame(settings_frame, text="Text Positions (Left, Top, Right, Bottom)", padding="10")
        pos_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(10,0))
        
        ttk.Label(pos_frame, text="Name Box:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(pos_frame, textvariable=self.name_box, width=30).grid(row=0, column=1, padx=5)
        
        ttk.Label(pos_frame, text="College Box:").grid(row=1, column=0, sticky=tk.W, pady=(5,0))
        ttk.Entry(pos_frame, textvariable=self.univ_box, width=30).grid(row=1, column=1, padx=5, pady=(5,0))
        
        # Preview section with sample data
        preview_frame = ttk.LabelFrame(main_frame, text="Live Preview", padding="10")
        preview_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Preview controls
        preview_controls = ttk.Frame(preview_frame)
        preview_controls.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        ttk.Label(preview_controls, text="Sample Name:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(preview_controls, textvariable=self.preview_name, width=20).grid(row=0, column=1, padx=5)
        
        ttk.Label(preview_controls, text="Sample College:").grid(row=0, column=2, sticky=tk.W, padx=(20,0))
        ttk.Entry(preview_controls, textvariable=self.preview_college, width=25).grid(row=0, column=3, padx=5)
        
        ttk.Button(preview_controls, text="Update Preview", command=self.update_preview).grid(row=0, column=4, padx=10)
        
        # Preview image
        self.preview_label = ttk.Label(preview_frame, text="Load a template to see preview", 
                                      background="white", relief="solid", borderwidth=1)
        self.preview_label.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Control buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=3, pady=10)
        
        ttk.Button(button_frame, text="Load Template", command=self.load_preview).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Generate Certificates", command=self.start_generation).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Test One Certificate", command=self.test_certificate).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Clear Log", command=self.clear_log).pack(side=tk.LEFT, padx=5)
        
        # Log section
        log_frame = ttk.LabelFrame(main_frame, text="Generation Log", padding="10")
        log_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, width=80)
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(5, weight=1)
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(1, weight=1)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        
    def browse_template(self):
        filename = filedialog.askopenfilename(
            title="Select Certificate Template",
            filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp *.tiff"), ("All files", "*.*")]
        )
        if filename:
            self.template_path.set(filename)
            self.load_preview()
            
    def browse_excel(self):
        filename = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.excel_path.set(filename)
            
    def browse_output(self):
        directory = filedialog.askdirectory(title="Select Output Directory")
        if directory:
            self.output_dir.set(directory)
            
    def browse_font(self):
        filename = filedialog.askopenfilename(
            title="Select Font File",
            filetypes=[("Font files", "*.ttf *.otf"), ("All files", "*.*")]
        )
        if filename:
            self.font_path.set(filename)
            self.update_preview()
            
    def browse_bold_font(self):
        filename = filedialog.askopenfilename(
            title="Select Bold Font File",
            filetypes=[("Font files", "*.ttf *.otf"), ("All files", "*.*")]
        )
        if filename:
            self.font_bold_path.set(filename)
            self.update_preview()
            
    def load_preview(self):
        if not self.template_path.get():
            messagebox.showerror("Error", "Please select a template file first")
            return
            
        try:
            self.update_preview()
            self.log("Template loaded successfully")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load template: {str(e)}")
            
    def update_preview(self):
        if not self.template_path.get():
            return
            
        try:
            # Create a preview with sample text
            img = Image.open(self.template_path.get()).convert("RGB")
            draw = ImageDraw.Draw(img)
            
            # Parse position boxes
            try:
                name_box = tuple(map(int, self.name_box.get().split(',')))
                univ_box = tuple(map(int, self.univ_box.get().split(',')))
                
                # Draw name
                name_font, name_width, name_height = self.fit_text(
                    draw, self.preview_name.get(), self.font_bold_path.get(), 
                    name_box, self.name_max_font.get(), self.name_min_font.get()
                )
                name_x, name_y = self.center_text(name_box, name_width, name_height)
                draw.text((name_x, name_y), self.preview_name.get(), font=name_font, fill=(0, 0, 0))
                
                # Draw college
                univ_font, univ_width, univ_height = self.fit_text(
                    draw, self.preview_college.get(), self.font_path.get(),
                    univ_box, self.univ_max_font.get(), self.univ_min_font.get()
                )
                univ_x, univ_y = self.left_align_text(univ_box, univ_height)
                draw.text((univ_x, univ_y), self.preview_college.get(), font=univ_font, fill=(0, 0, 0))
                
            except ValueError as e:
                self.log(f"Position format error: {e}")
                return
                
            # Resize for preview
            preview_img = img.copy()
            preview_img.thumbnail((400, 300))
            photo = ImageTk.PhotoImage(preview_img)
            
            self.preview_label.configure(image=photo)
            self.preview_label.image = photo
            
        except Exception as e:
            self.log(f"Preview error: {str(e)}")
            
    def test_certificate(self):
        """Generate a single test certificate with preview data"""
        if not self.template_path.get():
            messagebox.showerror("Error", "Please select a template file first")
            return
            
        try:
            os.makedirs(self.output_dir.get(), exist_ok=True)
            
            # Create test certificate
            img = Image.open(self.template_path.get()).convert("RGB")
            draw = ImageDraw.Draw(img)
            
            name_box = tuple(map(int, self.name_box.get().split(',')))
            univ_box = tuple(map(int, self.univ_box.get().split(',')))
            
            # Draw name
            name_font, name_width, name_height = self.fit_text(
                draw, self.preview_name.get(), self.font_bold_path.get(),
                name_box, self.name_max_font.get(), self.name_min_font.get()
            )
            name_x, name_y = self.center_text(name_box, name_width, name_height)
            draw.text((name_x, name_y), self.preview_name.get(), font=name_font, fill=(0, 0, 0))
            
            # Draw college
            univ_font, univ_width, univ_height = self.fit_text(
                draw, self.preview_college.get(), self.font_path.get(),
                univ_box, self.univ_max_font.get(), self.univ_min_font.get()
            )
            univ_x, univ_y = self.left_align_text(univ_box, univ_height)
            draw.text((univ_x, univ_y), self.preview_college.get(), font=univ_font, fill=(0, 0, 0))
            
            # Save test certificate
            test_path = os.path.join(self.output_dir.get(), "TEST_Certificate.png")
            img.save(test_path, "PNG", dpi=(300, 300))
            
            if self.export_pdf.get():
                pdf_path = os.path.join(self.output_dir.get(), "TEST_Certificate.pdf")
                img.save(pdf_path, "PDF", resolution=300.0)
                
            self.log(f"✓ Test certificate generated: {test_path}")
            messagebox.showinfo("Test Complete", f"Test certificate saved to:\n{test_path}")
            
        except Exception as e:
            self.log(f"❌ Test failed: {str(e)}")
            messagebox.showerror("Error", f"Test generation failed: {str(e)}")
            
    def start_generation(self):
        if not all([self.template_path.get(), self.excel_path.get()]):
            messagebox.showerror("Error", "Please select both template and Excel files")
            return
            
        thread = threading.Thread(target=self.generate_certificates)
        thread.daemon = True
        thread.start()
        
    def generate_certificates(self):
        try:
            self.log("Starting certificate generation...")
            
            # Parse position boxes
            name_box = tuple(map(int, self.name_box.get().split(',')))
            univ_box = tuple(map(int, self.univ_box.get().split(',')))
            
            # Create output directory
            os.makedirs(self.output_dir.get(), exist_ok=True)
            
            # Read Excel data
            df = pd.read_excel(self.excel_path.get(), sheet_name=0, header=0)
            names = df['NAME'].astype(str).str.strip().tolist()
            univs = df['COLLEGE NAME'].astype(str).str.strip().tolist()
            
            # Load template
            base = Image.open(self.template_path.get()).convert("RGB")
            
            successful = 0
            total = len(names)
            
            for i, (name, univ) in enumerate(zip(names, univs), 1):
                if not name or name.lower() in ['nan', 'none', '']:
                    continue
                    
                self.log(f"Processing {i}/{total}: {name}")
                
                try:
                    img = base.copy()
                    draw = ImageDraw.Draw(img)
                    
                    # Process name
                    name_font, name_width, name_height = self.fit_text(
                        draw, name, self.font_bold_path.get(), name_box, 
                        self.name_max_font.get(), self.name_min_font.get()
                    )
                    name_x, name_y = self.center_text(name_box, name_width, name_height)
                    draw.text((name_x, name_y), name, font=name_font, fill=(0, 0, 0))
                    
                    # Process college
                    univ_font, univ_width, univ_height = self.fit_text(
                        draw, univ, self.font_path.get(), univ_box,
                        self.univ_max_font.get(), self.univ_min_font.get()
                    )
                    univ_x, univ_y = self.left_align_text(univ_box, univ_height)
                    draw.text((univ_x, univ_y), univ, font=univ_font, fill=(0, 0, 0))
                    
                    # Save files
                    safe_name = "".join(c for c in name if c.isalnum() or c in " _-").rstrip()
                    
                    # PNG
                    png_path = os.path.join(self.output_dir.get(), f"Certificate_{safe_name}.png")
                    img.save(png_path, "PNG", dpi=(300, 300))
                    
                    # PDF
                    if self.export_pdf.get():
                        pdf_path = os.path.join(self.output_dir.get(), f"Certificate_{safe_name}.pdf")
                        img.save(pdf_path, "PDF", resolution=300.0)
                    
                    successful += 1
                    self.log(f"✓ Generated certificate for {name}")
                    
                except Exception as e:
                    self.log(f"✗ Failed to generate certificate for {name}: {str(e)}")
            
            self.log(f"\n✅ GENERATION COMPLETE!")
            self.log(f"Successfully generated {successful} out of {total} certificates")
            self.log(f"Output folder: {os.path.abspath(self.output_dir.get())}")
            
            messagebox.showinfo("Complete", f"Generated {successful} certificates!\nOutput: {self.output_dir.get()}")
            
        except Exception as e:
            self.log(f"❌ ERROR: {str(e)}")
            messagebox.showerror("Error", f"Generation failed: {str(e)}")
    
    def fit_text(self, draw, text, font_path, box, max_size, min_size):
        L, T, R, B = box
        max_width = R - L
        max_height = B - T
        
        for font_size in range(max_size, min_size - 1, -1):
            try:
                font = ImageFont.truetype(font_path, font_size)
                bbox = draw.textbbox((0, 0), text, font=font)
                text_width = bbox[2] - bbox[0]
                text_height = bbox[3] - bbox[1]
                
                if text_width <= max_width and text_height <= max_height:
                    return font, text_width, text_height
            except:
                continue
        
        font = ImageFont.truetype(font_path, min_size)
        bbox = draw.textbbox((0, 0), text, font=font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        return font, text_width, text_height
    
    def center_text(self, box, text_width, text_height):
        L, T, R, B = box
        x = L + (R - L - text_width) / 2
        y = T + (B - T - text_height) / 2
        return x, y
    
    def left_align_text(self, box, text_height):
        L, T, R, B = box
        x = L
        y = T + (B - T - text_height) / 2
        return x, y
    
    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def clear_log(self):
        self.log_text.delete(1.0, tk.END)

def main():
    root = tk.Tk()
    app = CertificateGenerator(root)
    root.mainloop()

if __name__ == "__main__":
    main()