import tkinter as tk
import customtkinter as ctk
from tkinter import filedialog, colorchooser, messagebox
from PIL import Image, ImageTk, ImageDraw, ImageEnhance
import requests
import io
import os
import sys
from docx import Document
from docx.shared import Inches
import dotenv
import subprocess
import time

# Load environment variables
dotenv.load_dotenv()

class PassportPhotoApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Professional Passport Photo Generator")
        self.root.geometry("900x800")
        
        # Setting up CustomTkinter theme
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        
        # Initialize variables
        self.image = None
        self.original_image = None
        self.processed_image = None
        self.border_color = (0, 0, 0)  # Default color black
        self.border_width = 3  # Default border width (3/4 pt)
        self.bg_color = (255, 255, 255)
        self.image_preview_size = (400, 400)
        self.zoom_factor = 1.0
        self.brightness_factor = 1.0
        self.contrast_factor = 1.0
        self.background_removed = False  # Track if background has been removed
        
        # Default output file path in user's documents folder
        self.default_output_path = os.path.join(os.path.expanduser("~"), "passport_photos.docx")
        self.output_file_path = self.default_output_path
        self.save_for_later = False  # Track if user wants to save to custom location
        
        # Create main container
        self.main_frame = ctk.CTkFrame(root)
        self.main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Left panel for controls
        self.control_frame = ctk.CTkFrame(self.main_frame, width=250)
        self.control_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5, pady=5)
        
        # Right panel for image display
        self.image_frame = ctk.CTkFrame(self.main_frame)
        self.image_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Create control widgets
        self.create_upload_section()
        self.create_edit_section()
        self.create_output_section()
        
        # Create image display area
        self.create_image_display()
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        self.status_bar = ctk.CTkLabel(root, textvariable=self.status_var, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Check if default file exists on first launch
        self.check_first_launch()
    
    def check_first_launch(self):
        """Check if this is the first launch by looking for the default output file"""
        config_dir = os.path.join(os.path.expanduser("~"), ".passport_photo_app")
        config_file = os.path.join(config_dir, "config.txt")
        
        # Create config directory if it doesn't exist
        if not os.path.exists(config_dir):
            os.makedirs(config_dir, exist_ok=True)
            
            # This is first launch, create default document
            if not os.path.exists(self.default_output_path):
                self.create_empty_document()
                
            # Create config file to mark first launch complete
            with open(config_file, "w") as f:
                f.write(f"default_path={self.default_output_path}\n")
                f.write(f"last_launch={time.time()}\n")
    
    def create_empty_document(self):
        """Create an empty document on first launch"""
        try:
            doc = Document()
            # Set page margins (in inches)
            for section in doc.sections:
                section.top_margin = Inches(0.2)
                section.left_margin = Inches(0.2)
                section.bottom_margin = Inches(0.2)
                section.right_margin = Inches(0.2)
            
            # Create empty table
            table = doc.add_table(rows=1, cols=6)
            doc.save(self.default_output_path)
            self.update_status(f"Created default document at {self.default_output_path}")
        except Exception as e:
            self.update_status(f"Could not create default document: {e}")
    
    def create_upload_section(self):
        section = ctk.CTkFrame(self.control_frame)
        section.pack(fill=tk.X, pady=5, padx=5)
        
        label = ctk.CTkLabel(section, text="1. Upload Image", font=("Arial", 12, "bold"))
        label.pack(anchor=tk.W)
        
        self.upload_button = ctk.CTkButton(
            section, 
            text="Select Image", 
            command=self.upload_image,
            fg_color="#4CAF50",
            hover_color="#45a049"
        )
        self.upload_button.pack(fill=tk.X, pady=5)
        
    def create_edit_section(self):
        section = ctk.CTkFrame(self.control_frame)
        section.pack(fill=tk.X, pady=5, padx=5)
        
        label = ctk.CTkLabel(section, text="2. Edit Image", font=("Arial", 12, "bold"))
        label.pack(anchor=tk.W)
        
        # Background color
        self.bg_color_button = ctk.CTkButton(
            section, 
            text="Background Color", 
            command=self.select_bg_color
        )
        self.bg_color_button.pack(fill=tk.X, pady=2)
        
        # Remove background
        self.remove_bg_button = ctk.CTkButton(
            section, 
            text="Remove Background", 
            command=self.remove_bg,
            fg_color="#2196F3",
            hover_color="#0b7dda"
        )
        self.remove_bg_button.pack(fill=tk.X, pady=2)
        
        # Image adjustments
        adjust_frame = ctk.CTkFrame(section)
        adjust_frame.pack(fill=tk.X, pady=5)
        
        # Brightness
        ctk.CTkLabel(adjust_frame, text="Brightness").pack(anchor=tk.W)
        self.brightness_slider = ctk.CTkSlider(
            adjust_frame, 
            from_=0.5, 
            to=1.5, 
            command=self.adjust_brightness
        )
        self.brightness_slider.set(1.0)
        self.brightness_slider.pack(fill=tk.X)
        
        # Contrast
        ctk.CTkLabel(adjust_frame, text="Contrast").pack(anchor=tk.W, pady=(5,0))
        self.contrast_slider = ctk.CTkSlider(
            adjust_frame, 
            from_=0.5, 
            to=1.5, 
            command=self.adjust_contrast
        )
        self.contrast_slider.set(1.0)
        self.contrast_slider.pack(fill=tk.X)
    
    def create_output_section(self):
        section = ctk.CTkFrame(self.control_frame)
        section.pack(fill=tk.X, pady=5, padx=5)
        
        label = ctk.CTkLabel(section, text="3. Generate Output", font=("Arial", 12, "bold"))
        label.pack(anchor=tk.W)
        
        # Save for later checkbox
        self.save_var = tk.BooleanVar(value=False)
        self.save_checkbox = ctk.CTkCheckBox(
            section,
            text="Save the file for later",
            variable=self.save_var,
            command=self.toggle_save_option
        )
        self.save_checkbox.pack(anchor=tk.W, pady=5)
        
        # Automated button
        self.auto_button = ctk.CTkButton(
            section, 
            text="Auto Generate", 
            command=self.auto_generate,
            fg_color="#9C27B0",
            hover_color="#7B1FA2"
        )
        self.auto_button.pack(fill=tk.X, pady=10)
        
        # Generate button
        self.generate_button = ctk.CTkButton(
            section, 
            text="Generate Passport Photo", 
            command=self.generate_passport_photo,
            fg_color="#9C27B0",
            hover_color="#7B1FA2"
        )
        self.generate_button.pack(fill=tk.X, pady=10)
    
    def toggle_save_option(self):
        """Handle save checkbox toggle"""
        self.save_for_later = self.save_var.get()
    
    def create_image_display(self):
        # Image preview label - No text by default to prevent "No image loaded" showing up
        self.image_label = ctk.CTkLabel(
            self.image_frame, 
            text="",
            width=self.image_preview_size[0], 
            height=self.image_preview_size[1]
        )
        self.image_label.pack(pady=10)
        
        # Zoom controls
        zoom_frame = ctk.CTkFrame(self.image_frame)
        zoom_frame.pack(pady=5)
        
        ctk.CTkButton(
            zoom_frame, 
            text="Zoom In", 
            width=80,
            command=lambda: self.adjust_zoom(1.1)
        ).pack(side=tk.LEFT, padx=5)
        
        ctk.CTkButton(
            zoom_frame, 
            text="Zoom Out", 
            width=80,
            command=lambda: self.adjust_zoom(0.9)
        ).pack(side=tk.LEFT, padx=5)
        
        ctk.CTkButton(
            zoom_frame, 
            text="Reset Zoom", 
            width=80,
            command=lambda: self.adjust_zoom(1.0, reset=True)
        ).pack(side=tk.LEFT, padx=5)
    
    def update_status(self, message):
        self.status_var.set(message)
        self.root.update_idletasks()
    
    def upload_image(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("Image files", "*.png;*.jpg;*.jpeg;*.webp")]
        )
        if file_path:
            try:
                self.update_status("Loading image...")
                self.image = Image.open(file_path)
                self.original_image = self.image.copy()
                self.processed_image = None
                self.display_image_preview(self.image)
                self.update_status(f"Loaded: {os.path.basename(file_path)}")
                
                # Reset adjustments
                self.brightness_slider.set(1.0)
                self.contrast_slider.set(1.0)
                self.zoom_factor = 1.0
                
                messagebox.showinfo(
                    "Image Loaded", 
                    "Image uploaded successfully!\n\n"
                    "1. Select a background color\n"
                    "2. Click 'Remove Background'\n"
                    "3. Adjust image if needed"
                )
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load image: {str(e)}")
                self.update_status("Error loading image")

    def display_image_preview(self, image):
        try:
            # Calculate new size preserving aspect ratio
            width, height = image.size
            ratio = min(
                self.image_preview_size[0] / width, 
                self.image_preview_size[1] / height
            ) * self.zoom_factor
            
            new_size = (int(width * ratio), int(height * ratio))
            image_resized = image.resize(new_size, Image.LANCZOS)
            
            photo = ImageTk.PhotoImage(image_resized)
            # Remove any text when displaying image
            self.image_label.configure(image=photo, text="")
            self.image_label.image = photo
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to display image: {str(e)}")

    def select_bg_color(self):
        if not self.image:
            messagebox.showerror("Error", "Please upload an image first")
            return
            
        color_code = colorchooser.askcolor(
            title="Choose background color",
            initialcolor=self.bg_color
        )
        if color_code[1]:
            self.bg_color = tuple(map(int, color_code[0]))
            self.update_status(f"Background color set to RGB{self.bg_color}")

    def remove_bg(self):
        if not self.image:
            messagebox.showerror("Error", "Please upload an image first")
            return
            
        api_key = os.getenv("REMOVE_BG_API_KEY")
        if not api_key:
            messagebox.showerror("Error", "API key not configured")
            return
            
        try:
            self.update_status("Removing background... (this may take a moment)")
            self.root.config(cursor="watch")
            self.root.update()
            
            buffered = io.BytesIO()
            self.image.save(buffered, format="PNG")
            buffered.seek(0)

            response = requests.post(
                "https://api.remove.bg/v1.0/removebg",
                files={"image_file": buffered},
                headers={"X-Api-Key": api_key},
                timeout=30
            )

            if response.status_code == 200:
                self.image = Image.open(io.BytesIO(response.content))
                
                if self.image.mode == "RGBA":
                    new_image = Image.new("RGBA", self.image.size, self.bg_color + (255,))
                    new_image.paste(self.image, (0, 0), self.image)
                    self.image = new_image.convert("RGB")
                
                self.processed_image = self.image.copy()
                self.background_removed = True  # Set flag that background was removed
                self.display_image_preview(self.image)
                self.update_status("Background removed successfully")
            else:
                error_msg = response.json().get("errors", [{}])[0].get("title", "Unknown error")
                messagebox.showerror("Error", f"Remove.bg failed: {error_msg}")
                self.update_status("Background removal failed")
                
        except requests.exceptions.RequestException as e:
            messagebox.showerror("Error", f"Network error: {str(e)}")
            self.update_status("Network error occurred")
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred: {str(e)}")
            self.update_status("Error processing image")
        finally:
            self.root.config(cursor="")
    
    def adjust_brightness(self, value):
        self.brightness_factor = float(value)
        self.apply_image_adjustments()
    
    def adjust_contrast(self, value):
        self.contrast_factor = float(value)
        self.apply_image_adjustments()
    
    def apply_image_adjustments(self):
        # Allow adjustments even if background hasn't been processed
        if not self.processed_image and not self.original_image:
            return
            
        try:
            # If background has been removed, use processed image; otherwise use original
            if self.background_removed and self.processed_image:
                img = self.processed_image.copy()
            elif self.original_image:
                img = self.original_image.copy()
            else:
                return
                
            # Apply brightness
            enhancer = ImageEnhance.Brightness(img)
            img = enhancer.enhance(self.brightness_factor)
            
            # Apply contrast
            enhancer = ImageEnhance.Contrast(img)
            img = enhancer.enhance(self.contrast_factor)
            
            self.image = img
            self.display_image_preview(self.image)
            self.update_status(f"Image adjusted: Brightness {self.brightness_factor:.2f}, Contrast {self.contrast_factor:.2f}")
        except Exception as e:
            self.update_status(f"Adjustment error: {str(e)}")

    def adjust_zoom(self, factor, reset=False):
        if reset:
            self.zoom_factor = 1.0
        else:
            self.zoom_factor *= factor
            self.zoom_factor = max(0.1, min(self.zoom_factor, 5.0))  # Limit zoom range
            
        if self.image:
            self.display_image_preview(self.image)
            self.update_status(f"Zoom: {int(self.zoom_factor * 100)}%")

    def auto_generate(self):
        """Automatically generate passport photos with default settings"""
        if not self.image:
            messagebox.showerror("Error", "Please upload an image first")
            return
            
        try:
            self.update_status("Auto generating passport photos...")
            
            # Set default values
            self.border_color = (0, 0, 0)  # border color
            self.border_width = 3  # 3/4 pt
            
            # Generate the document
            self.generate_passport_photo(auto_mode=True)
            
        except Exception as e:
            messagebox.showerror("Error", f"Auto generation failed: {str(e)}")
            self.update_status("Auto generation failed")

    def close_document_if_open(self, file_path):
        """Attempt to close document if it's open"""
        try:
            # If file doesn't exist yet, nothing to close
            if not os.path.exists(file_path):
                return True
                
            # Try to rename the file temporarily, if it fails, it's likely open
            temp_path = file_path + ".temp"
            try:
                os.rename(file_path, temp_path)
                os.rename(temp_path, file_path)
                # File is not open, we can proceed
                return True
            except OSError:
                # File is likely open, attempt to close it automatically
                self.update_status("Document appears to be open. Attempting to close it...")
                
                try:
                    # Try to force close the document with system-specific commands
                    if os.name == 'nt':  # Windows
                        # Try to kill processes that might have the file open
                        subprocess.run(['taskkill', '/f', '/im', 'winword.exe'], 
                                       stdout=subprocess.DEVNULL, 
                                       stderr=subprocess.DEVNULL)
                        time.sleep(1)  # Give it time to close
                    else:  # macOS or Linux
                        # Try to kill processes that might have the file open
                        file_name = os.path.basename(file_path)
                        subprocess.run(['pkill', '-f', file_name], 
                                       stdout=subprocess.DEVNULL, 
                                       stderr=subprocess.DEVNULL)
                        time.sleep(1)  # Give it time to close
                        
                    # Check if our attempt worked by trying to rename again
                    try:
                        os.rename(file_path, temp_path)
                        os.rename(temp_path, file_path)
                        self.update_status("Successfully closed the document.")
                        return True
                    except OSError:
                        # Automatic close failed, ask user to manually close
                        if messagebox.askyesno(
                            "File is Open", 
                            f"The document appears to be open in another program.\n"
                            f"Please close it manually to continue.\n\n"
                            f"Click Yes when you've closed the document."
                        ):
                            # Try again after user action
                            try:
                                os.rename(file_path, temp_path)
                                os.rename(temp_path, file_path)
                                return True
                            except OSError:
                                messagebox.showerror(
                                    "File Still Open", 
                                    "The document is still open. Please close it and try again."
                                )
                                return False
                        else:
                            return False
                except Exception as e:
                    # If automatic closing fails, fall back to manual close
                    if messagebox.askyesno(
                        "File is Open", 
                        f"The document appears to be open in another program.\n"
                        f"Please close it to continue.\n\n"
                        f"Click Yes when you've closed the document."
                    ):
                        # Try again after user action
                        try:
                            os.rename(file_path, temp_path)
                            os.rename(temp_path, file_path)
                            return True
                        except OSError:
                            messagebox.showerror(
                                "File Still Open", 
                                "The document is still open. Please close it and try again."
                            )
                            return False
                    else:
                        return False
        except Exception as e:
            # If there's any other error, we'll assume it's safe to proceed
            self.update_status(f"Note: {str(e)}")
            return True
    
    def generate_passport_photo(self, auto_mode=False):
        if not self.image:
            messagebox.showerror("Error", "Please process an image first")
            return
            
        try:
            self.update_status("Generating passport photos...")
            self.root.config(cursor="watch")
            self.root.update()
            
            # Standard passport photo size (35x45mm at 300dpi)
            photo_width, photo_height = 413, 531  # 35mm x 45mm at 300 DPI
            
            # Resize image maintaining aspect ratio
            img = self.image.copy()
            aspect_ratio = img.width / img.height
            
            # Determine dimensions to fit within the passport photo size
            # We'll fill the width but align to bottom
            if aspect_ratio > photo_width / photo_height:  # Image is wider than passport ratio
                new_width = photo_width - (2 * self.border_width)
                new_height = int(new_width / aspect_ratio)
            else:  # Image is taller than passport ratio
                new_height = photo_height - (2 * self.border_width)
                new_width = int(new_height * aspect_ratio)
                
            img = img.resize((new_width, new_height), Image.LANCZOS)
            
            # Create canvas with border
            bw = self.border_width
            bordered = Image.new("RGB", (photo_width, photo_height), self.border_color)
            
            # Create white background inside border
            inner_bg = Image.new("RGB", (photo_width - 2*bw, photo_height - 2*bw), self.bg_color)
            bordered.paste(inner_bg, (bw, bw))
            
            # Calculate offsets - center horizontally, align to bottom vertically
            x_offset = (photo_width - new_width) // 2
            
            # Align to bottom - place the image at the bottom of the passport photo area
            # Keep a small margin (same as border width) from the bottom border
            y_offset = photo_height - new_height - bw
            
            # Paste resized image onto the canvas, aligned to bottom
            bordered.paste(img, (x_offset, y_offset))
            
            # Determine where to save the file
            if self.save_for_later:
                # If user wants to save to custom location
                file_path = filedialog.asksaveasfilename(
                    defaultextension=".docx",
                    filetypes=[("Word Documents", "*.docx")],
                    initialfile="passport_photos.docx"
                )
                if not file_path:
                    self.update_status("Save canceled")
                    self.root.config(cursor="")
                    return
                self.output_file_path = file_path
            else:
                # Use the default path
                self.output_file_path = self.default_output_path
            
            # Check if we can access the file
            if not self.close_document_if_open(self.output_file_path):
                self.update_status("Cannot access file, may be in use")
                self.root.config(cursor="")
                return
            
            # Create new document or load existing
            if os.path.exists(self.output_file_path):
                try:
                    doc = Document(self.output_file_path)
                    # Clear existing tables
                    for table in doc.tables:
                        # We'll remove and recreate the table
                        doc._body._element.remove(table._element)
                except Exception:
                    # If loading fails, create a new document
                    doc = Document()
            else:
                doc = Document()
            
            # Set page margins (in inches)
            for section in doc.sections:
                section.top_margin = Inches(0.2)
                section.left_margin = Inches(0.2)
                section.bottom_margin = Inches(0.2)
                section.right_margin = Inches(0.2)
            
            # Create 1 row of 6 photos
            table = doc.add_table(rows=1, cols=6)
            
            # Save image to bytes for insertion
            img_byte_arr = io.BytesIO()
            bordered.save(img_byte_arr, format='PNG')
            img_byte_arr.seek(0)
            
            # Add photos to table
            for row in table.rows:
                for cell in row.cells:
                    paragraph = cell.paragraphs[0]
                    run = paragraph.add_run()
                    run.add_picture(img_byte_arr, width=Inches(1.30))  # 35mm
                    img_byte_arr.seek(0)
            
            # Save the document
            doc.save(self.output_file_path)
            
            # Open the document
            try:
                if os.name == 'nt':  # Windows
                    os.startfile(self.output_file_path)
                else:  # macOS and Linux
                    opener = "open" if sys.platform == "darwin" else "xdg-open"
                    subprocess.call([opener, self.output_file_path])
                
                messagebox.showinfo(
                    "Success", 
                    f"Passport photos updated successfully!\n\n"
                    f"Document located at:\n{self.output_file_path}\n\n"
                    f"Developed by Atanu Kar"
                )
                self.update_status(f"Document updated and opened")
            except Exception as e:
                messagebox.showinfo(
                    "Success", 
                    f"Passport photos updated successfully!\n\n"
                    f"Document located at:\n{self.output_file_path}\n\n"
                    f"Could not open automatically: {str(e)}\n\n"
                    f"Developed by Atanu Kar"
                )
                self.update_status(f"Document updated but could not open")
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to generate document: {str(e)}")
            self.update_status("Document generation failed")
        finally:
            self.root.config(cursor="")


if __name__ == "__main__":
    root = ctk.CTk()
    app = PassportPhotoApp(root)
    root.mainloop()