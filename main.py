import customtkinter as ctk
import os
import openpyxl
import re
import json
import csv
from tkinter import filedialog, messagebox
from datetime import datetime
from pathlib import Path
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.units import inch

# Set appearance mode and color theme
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class LicenseCounterApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        # Configure window
        self.title("Professional License Counter")
        self.geometry("1200x800")
        
        # Initialize variables
        self.current_file = None
        self.search_history = []
        self.recent_files = []
        self.last_results = None
        self.load_settings()
        
        # Create UI
        self.create_widgets()
        
    def create_widgets(self):
        # Configure grid
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        
        # Sidebar
        self.sidebar = ctk.CTkFrame(self, width=250, corner_radius=0)
        self.sidebar.grid(row=0, column=0, rowspan=4, sticky="nsew")
        self.sidebar.grid_rowconfigure(8, weight=1)
        
        # Logo/Title
        self.logo_label = ctk.CTkLabel(
            self.sidebar, 
            text="License Counter", 
            font=ctk.CTkFont(size=24, weight="bold")
        )
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))
        
        self.version_label = ctk.CTkLabel(
            self.sidebar, 
            text="v2.0 Professional", 
            font=ctk.CTkFont(size=12),
            text_color="gray"
        )
        self.version_label.grid(row=1, column=0, padx=20, pady=(0, 20))
        
        # Appearance mode
        self.appearance_label = ctk.CTkLabel(self.sidebar, text="Appearance Mode:", anchor="w")
        self.appearance_label.grid(row=2, column=0, padx=20, pady=(10, 0))
        
        self.appearance_mode = ctk.CTkOptionMenu(
            self.sidebar, 
            values=["Dark", "Light", "System"],
            command=self.change_appearance_mode
        )
        self.appearance_mode.grid(row=3, column=0, padx=20, pady=(0, 10))
        self.appearance_mode.set("Dark")
        
        # Recent Files Section
        self.recent_label = ctk.CTkLabel(
            self.sidebar, 
            text="Recent Files:", 
            anchor="w",
            font=ctk.CTkFont(weight="bold")
        )
        self.recent_label.grid(row=4, column=0, padx=20, pady=(20, 5))
        
        self.recent_frame = ctk.CTkScrollableFrame(self.sidebar, height=150)
        self.recent_frame.grid(row=5, column=0, padx=20, pady=(0, 10), sticky="ew")
        self.update_recent_files_display()
        
        # Search History Section
        self.history_label = ctk.CTkLabel(
            self.sidebar, 
            text="Search History:", 
            anchor="w",
            font=ctk.CTkFont(weight="bold")
        )
        self.history_label.grid(row=6, column=0, padx=20, pady=(10, 5))
        
        self.history_frame = ctk.CTkScrollableFrame(self.sidebar, height=150)
        self.history_frame.grid(row=7, column=0, padx=20, pady=(0, 20), sticky="ew")
        self.update_history_display()
        
        # Main content area
        self.main_frame = ctk.CTkFrame(self, corner_radius=10)
        self.main_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(3, weight=1)
        
        # Search section
        self.search_frame = ctk.CTkFrame(self.main_frame)
        self.search_frame.grid(row=0, column=0, padx=20, pady=20, sticky="ew")
        self.search_frame.grid_columnconfigure(1, weight=1)
        
        self.search_label = ctk.CTkLabel(
            self.search_frame, 
            text="License Type:", 
            font=ctk.CTkFont(size=14, weight="bold")
        )
        self.search_label.grid(row=0, column=0, padx=(10, 10), pady=10)
        
        self.search_entry = ctk.CTkEntry(
            self.search_frame, 
            placeholder_text="Enter license type (e.g., 'app', 'demo')",
            height=40,
            font=ctk.CTkFont(size=14)
        )
        self.search_entry.grid(row=0, column=1, padx=10, pady=10, sticky="ew")
        self.search_entry.bind("<Return>", lambda e: self.start_search())
        
        self.select_file_btn = ctk.CTkButton(
            self.search_frame,
            text="Select File",
            command=self.select_file,
            height=40,
            font=ctk.CTkFont(size=14)
        )
        self.select_file_btn.grid(row=0, column=2, padx=10, pady=10)
        
        self.search_btn = ctk.CTkButton(
            self.search_frame,
            text="Search",
            command=self.start_search,
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#1f6aa5",
            hover_color="#144870"
        )
        self.search_btn.grid(row=0, column=3, padx=(10, 10), pady=10)
        
        # File info section
        self.file_info_frame = ctk.CTkFrame(self.main_frame)
        self.file_info_frame.grid(row=1, column=0, padx=20, pady=(0, 10), sticky="ew")
        
        self.file_label = ctk.CTkLabel(
            self.file_info_frame,
            text="No file selected",
            font=ctk.CTkFont(size=12),
            text_color="gray"
        )
        self.file_label.grid(row=0, column=0, padx=10, pady=10, sticky="w")
        
        # Results section
        self.results_frame = ctk.CTkFrame(self.main_frame)
        self.results_frame.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="ew")
        self.results_frame.grid_columnconfigure((0, 1, 2), weight=1)
        
        self.total_licenses_card = self.create_stat_card(
            self.results_frame, "Total Licenses", "0", 0
        )
        self.matches_card = self.create_stat_card(
            self.results_frame, "Matches Found", "0", 1
        )
        self.unique_types_card = self.create_stat_card(
            self.results_frame, "Unique Types", "0", 2
        )
        
        # Results display with tabs
        self.tabview = ctk.CTkTabview(self.main_frame)
        self.tabview.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="nsew")
        
        # Create tabs
        self.tabview.add("Results")
        self.tabview.add("Visualization")
        self.tabview.add("Details")
        
        # Results tab
        self.results_text = ctk.CTkTextbox(
            self.tabview.tab("Results"),
            font=ctk.CTkFont(size=13),
            wrap="word"
        )
        self.results_text.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Visualization tab
        self.viz_frame = ctk.CTkFrame(self.tabview.tab("Visualization"))
        self.viz_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Details tab
        self.details_text = ctk.CTkTextbox(
            self.tabview.tab("Details"),
            font=ctk.CTkFont(family="Courier", size=12),
            wrap="word"
        )
        self.details_text.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Export section
        self.export_frame = ctk.CTkFrame(self.main_frame)
        self.export_frame.grid(row=4, column=0, padx=20, pady=(0, 20), sticky="ew")
        
        self.export_label = ctk.CTkLabel(
            self.export_frame,
            text="Export Results:",
            font=ctk.CTkFont(size=14, weight="bold")
        )
        self.export_label.grid(row=0, column=0, padx=10, pady=10)
        
        self.export_csv_btn = ctk.CTkButton(
            self.export_frame,
            text="Export CSV",
            command=lambda: self.export_results("csv"),
            state="disabled"
        )
        self.export_csv_btn.grid(row=0, column=1, padx=5, pady=10)
        
        self.export_json_btn = ctk.CTkButton(
            self.export_frame,
            text="Export JSON",
            command=lambda: self.export_results("json"),
            state="disabled"
        )
        self.export_json_btn.grid(row=0, column=2, padx=5, pady=10)
        
        self.export_pdf_btn = ctk.CTkButton(
            self.export_frame,
            text="Export PDF Report",
            command=lambda: self.export_results("pdf"),
            state="disabled"
        )
        self.export_pdf_btn.grid(row=0, column=3, padx=5, pady=10)
        
        self.clear_btn = ctk.CTkButton(
            self.export_frame,
            text="Clear Results",
            command=self.clear_results,
            fg_color="gray",
            hover_color="darkgray"
        )
        self.clear_btn.grid(row=0, column=4, padx=(20, 10), pady=10)
    
    def create_stat_card(self, parent, title, value, column):
        card = ctk.CTkFrame(parent)
        card.grid(row=0, column=column, padx=10, pady=10, sticky="ew")
        
        title_label = ctk.CTkLabel(
            card,
            text=title,
            font=ctk.CTkFont(size=12),
            text_color="gray"
        )
        title_label.pack(padx=20, pady=(15, 5))
        
        value_label = ctk.CTkLabel(
            card,
            text=value,
            font=ctk.CTkFont(size=32, weight="bold")
        )
        value_label.pack(padx=20, pady=(5, 15))
        
        return value_label
    
    def change_appearance_mode(self, mode):
        ctk.set_appearance_mode(mode.lower())
    
    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        
        if file_path:
            self.current_file = file_path
            self.file_label.configure(text=f"Selected: {os.path.basename(file_path)}")
            self.add_to_recent_files(file_path)
    
    def start_search(self):
        search_term = self.search_entry.get().strip()
        
        if not search_term:
            messagebox.showwarning("Input Required", "Please enter a license type to search.")
            return
        
        if not self.current_file:
            # Auto-select file if not selected
            self.select_file()
            if not self.current_file:
                return
        
        # Perform search
        self.perform_search(self.current_file, search_term)
        self.add_to_search_history(search_term)
    
    def perform_search(self, file_path, query):
        try:
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel file:\n{str(e)}")
            return
        
        query_lower = query.lower()
        matching_rows = []
        license_count = 0
        all_licenses = {}
        
        for row_idx, row in enumerate(sheet.iter_rows(min_col=1, max_col=1, values_only=True), start=1):
            cell_value = row[0]
            if cell_value is not None:
                cell_value_str = str(cell_value).lower()
                mini_row_arr = cell_value_str.split(',')
                
                for mini_row in mini_row_arr:
                    regex_pattern = r'(\d+)x\s*{}\\b'.format(re.escape(query_lower))
                    license_counts = re.findall(regex_pattern, mini_row, re.IGNORECASE)
                    
                    if license_counts:
                        count = sum(int(c) for c in license_counts)
                        matching_rows.append({
                            'row': row_idx,
                            'content': mini_row.strip(),
                            'count': count
                        })
                        license_count += count
                    
                    # Extract all license types for statistics
                    all_matches = re.findall(r'(\d+)x\s*(\w+)', mini_row, re.IGNORECASE)
                    for count, license_type in all_matches:
                        if license_type.lower() not in all_licenses:
                            all_licenses[license_type.lower()] = 0
                        all_licenses[license_type.lower()] += int(count)
        
        # Store results
        self.last_results = {
            'query': query,
            'file': file_path,
            'matches': matching_rows,
            'total_count': license_count,
            'all_licenses': all_licenses,
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
        # Update UI
        self.display_results()
    
    def display_results(self):
        if not self.last_results:
            return
        
        results = self.last_results
        
        # Update stat cards
        self.total_licenses_card.configure(text=str(results['total_count']))
        self.matches_card.configure(text=str(len(results['matches'])))
        self.unique_types_card.configure(text=str(len(results['all_licenses'])))
        
        # Update results text
        self.results_text.delete("1.0", "end")
        self.results_text.insert("1.0", f"Search Query: {results['query']}\\n")
        self.results_text.insert("end", f"File: {os.path.basename(results['file'])}\\n")
        self.results_text.insert("end", f"Timestamp: {results['timestamp']}\\n")
        self.results_text.insert("end", "=" * 80 + "\\n\\n")
        
        if results['matches']:
            self.results_text.insert("end", f"Found {len(results['matches'])} matching entries:\\n\\n")
            for idx, match in enumerate(results['matches'], 1):
                self.results_text.insert("end", f"{idx}. Row {match['row']}: {match['content']} ({match['count']} licenses)\\n")
        else:
            self.results_text.insert("end", "No matches found.\\n")
        
        # Update details
        self.details_text.delete("1.0", "end")
        self.details_text.insert("1.0", "All License Types Found:\\n")
        self.details_text.insert("end", "=" * 80 + "\\n\\n")
        
        if results['all_licenses']:
            sorted_licenses = sorted(results['all_licenses'].items(), key=lambda x: x[1], reverse=True)
            for license_type, count in sorted_licenses:
                self.details_text.insert("end", f"{license_type.ljust(30)} : {count} licenses\\n")
        else:
            self.details_text.insert("end", "No license data found.\\n")
        
        # Create visualization
        self.create_visualization()
        
        # Enable export buttons
        self.export_csv_btn.configure(state="normal")
        self.export_json_btn.configure(state="normal")
        self.export_pdf_btn.configure(state="normal")
    
    def create_visualization(self):
        # Clear previous visualization
        for widget in self.viz_frame.winfo_children():
            widget.destroy()
        
        if not self.last_results or not self.last_results['all_licenses']:
            no_data_label = ctk.CTkLabel(
                self.viz_frame,
                text="No data to visualize",
                font=ctk.CTkFont(size=16)
            )
            no_data_label.pack(expand=True)
            return
        
        # Create matplotlib figure
        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5))
        fig.patch.set_facecolor('#2b2b2b')
        
        licenses = self.last_results['all_licenses']
        sorted_licenses = sorted(licenses.items(), key=lambda x: x[1], reverse=True)[:10]
        
        if sorted_licenses:
            types = [item[0] for item in sorted_licenses]
            counts = [item[1] for item in sorted_licenses]
            
            # Bar chart
            ax1.bar(range(len(types)), counts, color='#1f6aa5')
            ax1.set_xticks(range(len(types)))
            ax1.set_xticklabels(types, rotation=45, ha='right')
            ax1.set_ylabel('License Count', color='white')
            ax1.set_title('Top 10 License Types', color='white', fontsize=14, fontweight='bold')
            ax1.tick_params(colors='white')
            ax1.set_facecolor('#2b2b2b')
            for spine in ax1.spines.values():
                spine.set_color('white')
            
            # Pie chart
            colors_pie = plt.cm.Blues(range(50, 250, 200 // len(types)))
            ax2.pie(counts, labels=types, autopct='%1.1f%%', startangle=90, colors=colors_pie)
            ax2.set_title('License Distribution', color='white', fontsize=14, fontweight='bold')
        
        plt.tight_layout()
        
        # Embed in tkinter
        canvas = FigureCanvasTkAgg(fig, master=self.viz_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
    
    def export_results(self, format_type):
        if not self.last_results:
            messagebox.showwarning("No Data", "No results to export.")
            return
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"license_report_{timestamp}"
        
        if format_type == "csv":
            file_path = filedialog.asksaveasfilename(
                defaultextension=".csv",
                initialfile=default_name,
                filetypes=[("CSV Files", "*.csv")]
            )
            if file_path:
                self.export_csv(file_path)
        
        elif format_type == "json":
            file_path = filedialog.asksaveasfilename(
                defaultextension=".json",
                initialfile=default_name,
                filetypes=[("JSON Files", "*.json")]
            )
            if file_path:
                self.export_json(file_path)
        
        elif format_type == "pdf":
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                initialfile=default_name,
                filetypes=[("PDF Files", "*.pdf")]
            )
            if file_path:
                self.export_pdf(file_path)
    
    def export_csv(self, file_path):
        try:
            with open(file_path, 'w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(['License Type', 'Count'])
                for license_type, count in sorted(self.last_results['all_licenses'].items()):
                    writer.writerow([license_type, count])
            messagebox.showinfo("Success", f"CSV exported successfully to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export CSV:\n{str(e)}")
    
    def export_json(self, file_path):
        try:
            export_data = {
                'query': self.last_results['query'],
                'file': os.path.basename(self.last_results['file']),
                'timestamp': self.last_results['timestamp'],
                'total_licenses': self.last_results['total_count'],
                'matches_found': len(self.last_results['matches']),
                'matches': self.last_results['matches'],
                'all_licenses': self.last_results['all_licenses']
            }
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(export_data, f, indent=2)
            messagebox.showinfo("Success", f"JSON exported successfully to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export JSON:\n{str(e)}")
    
    def export_pdf(self, file_path):
        try:
            doc = SimpleDocTemplate(file_path, pagesize=letter)
            story = []
            styles = getSampleStyleSheet()
            
            # Title
            title_style = ParagraphStyle(
                'CustomTitle',
                parent=styles['Heading1'],
                fontSize=24,
                textColor=colors.HexColor('#1f6aa5'),
                spaceAfter=30,
                alignment=1
            )
            story.append(Paragraph("License Counter Report", title_style))
            story.append(Spacer(1, 0.2 * inch))
            
            # Metadata
            meta_data = [
                ['Search Query:', self.last_results['query']],
                ['File:', os.path.basename(self.last_results['file'])],
                ['Timestamp:', self.last_results['timestamp']],
                ['Total Licenses:', str(self.last_results['total_count'])],
                ['Matches Found:', str(len(self.last_results['matches']))]
            ]
            
            meta_table = Table(meta_data, colWidths=[2*inch, 4*inch])
            meta_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#e0e0e0')),
                ('TEXTCOLOR', (0, 0), (-1, -1), colors.black),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 11),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            story.append(meta_table)
            story.append(Spacer(1, 0.3 * inch))
            
            # License breakdown
            story.append(Paragraph("License Breakdown", styles['Heading2']))
            story.append(Spacer(1, 0.1 * inch))
            
            license_data = [['License Type', 'Count']]
            for license_type, count in sorted(self.last_results['all_licenses'].items(), key=lambda x: x[1], reverse=True):
                license_data.append([license_type, str(count)])
            
            license_table = Table(license_data, colWidths=[4*inch, 2*inch])
            license_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f6aa5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 12),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            story.append(license_table)
            
            doc.build(story)
            messagebox.showinfo("Success", f"PDF report exported successfully to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export PDF:\n{str(e)}")
    
    def clear_results(self):
        self.results_text.delete("1.0", "end")
        self.details_text.delete("1.0", "end")
        self.total_licenses_card.configure(text="0")
        self.matches_card.configure(text="0")
        self.unique_types_card.configure(text="0")
        
        for widget in self.viz_frame.winfo_children():
            widget.destroy()
        
        self.last_results = None
        self.export_csv_btn.configure(state="disabled")
        self.export_json_btn.configure(state="disabled")
        self.export_pdf_btn.configure(state="disabled")
    
    def add_to_search_history(self, query):
        if query not in self.search_history:
            self.search_history.insert(0, query)
            self.search_history = self.search_history[:10]  # Keep last 10
            self.update_history_display()
            self.save_settings()
    
    def add_to_recent_files(self, file_path):
        if file_path not in self.recent_files:
            self.recent_files.insert(0, file_path)
            self.recent_files = self.recent_files[:5]  # Keep last 5
            self.update_recent_files_display()
            self.save_settings()
    
    def update_history_display(self):
        for widget in self.history_frame.winfo_children():
            widget.destroy()
        
        if not self.search_history:
            label = ctk.CTkLabel(self.history_frame, text="No history yet", text_color="gray")
            label.pack(pady=5)
        else:
            for query in self.search_history:
                btn = ctk.CTkButton(
                    self.history_frame,
                    text=query,
                    command=lambda q=query: self.use_history_item(q),
                    height=25,
                    fg_color="transparent",
                    border_width=1,
                    anchor="w"
                )
                btn.pack(fill="x", pady=2)
    
    def update_recent_files_display(self):
        for widget in self.recent_frame.winfo_children():
            widget.destroy()
        
        if not self.recent_files:
            label = ctk.CTkLabel(self.recent_frame, text="No recent files", text_color="gray")
            label.pack(pady=5)
        else:
            for file_path in self.recent_files:
                btn = ctk.CTkButton(
                    self.recent_frame,
                    text=os.path.basename(file_path),
                    command=lambda f=file_path: self.use_recent_file(f),
                    height=25,
                    fg_color="transparent",
                    border_width=1,
                    anchor="w"
                )
                btn.pack(fill="x", pady=2)
    
    def use_history_item(self, query):
        self.search_entry.delete(0, "end")
        self.search_entry.insert(0, query)
    
    def use_recent_file(self, file_path):
        if os.path.exists(file_path):
            self.current_file = file_path
            self.file_label.configure(text=f"Selected: {os.path.basename(file_path)}")
        else:
            messagebox.showwarning("File Not Found", f"The file no longer exists:\n{file_path}")
            self.recent_files.remove(file_path)
            self.update_recent_files_display()
            self.save_settings()
    
    def load_settings(self):
        settings_file = Path.home() / '.license_counter_settings.json'
        if settings_file.exists():
            try:
                with open(settings_file, 'r') as f:
                    settings = json.load(f)
                    self.search_history = settings.get('search_history', [])
                    self.recent_files = settings.get('recent_files', [])
            except:
                pass
    
    def save_settings(self):
        settings_file = Path.home() / '.license_counter_settings.json'
        try:
            settings = {
                'search_history': self.search_history,
                'recent_files': self.recent_files
            }
            with open(settings_file, 'w') as f:
                json.dump(settings, f, indent=2)
        except:
            pass
    
    def on_closing(self):
        self.save_settings()
        self.destroy()

if __name__ == "__main__":
    app = LicenseCounterApp()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()
