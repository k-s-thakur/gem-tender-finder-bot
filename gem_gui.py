import os
import sys
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

# Import scraping logic
from gem_bot import scrape_gem_bids, export_to_excel

class GeMScraperApp:
    def __init__(self, root):
        self.root = root
        self.root.title("GeM Portal Bid Scraper Bot")
        self.root.geometry("680x620")
        self.root.minsize(600, 550)

        # Configure style
        style = ttk.Style()
        style.theme_use('clam')
        
        # Colors
        self.primary_color = "#1F497D"
        self.secondary_color = "#2F5597"
        self.bg_color = "#F8F9FA"

        self.root.configure(bg=self.bg_color)

        self.is_running = False
        self.output_file = ""

        self.build_ui()

    def build_ui(self):
        # Header banner
        header_frame = tk.Frame(self.root, bg=self.primary_color, height=65)
        header_frame.pack(fill=tk.X, side=tk.TOP)
        header_frame.pack_propagate(False)

        title_lbl = tk.Label(
            header_frame, 
            text="GeM Portal Bid Scraper Bot", 
            font=("Segoe UI", 16, "bold"), 
            fg="white", 
            bg=self.primary_color
        )
        title_lbl.pack(pady=(10, 2))

        subtitle_lbl = tk.Label(
            header_frame, 
            text="Download bids to Excel with Full Item Names & Links for any District / Keyword", 
            font=("Segoe UI", 9), 
            fg="#D9E2EC", 
            bg=self.primary_color
        )
        subtitle_lbl.pack()

        # Main content
        content_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=15)
        content_frame.pack(fill=tk.BOTH, expand=True)

        # --- Settings Box ---
        settings_group = ttk.LabelFrame(content_frame, text=" Search & Filter Settings ", padding=12)
        settings_group.pack(fill=tk.X, pady=(0, 10))

        # Row 1: Search District / Keyword
        r1 = tk.Frame(settings_group)
        r1.pack(fill=tk.X, pady=4)
        tk.Label(r1, text="District / Keyword:", font=("Segoe UI", 10, "bold"), width=16, anchor="w").pack(side=tk.LEFT)
        self.search_var = tk.StringVar(value="dantewada")
        self.search_entry = ttk.Entry(r1, textvariable=self.search_var, font=("Segoe UI", 10))
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        # Row 2: Max Pages & Browser Visibility
        r2 = tk.Frame(settings_group)
        r2.pack(fill=tk.X, pady=4)
        tk.Label(r2, text="Pages to Scrape:", font=("Segoe UI", 10), width=16, anchor="w").pack(side=tk.LEFT)
        self.pages_var = tk.StringVar(value="All Pages")
        pages_combo = ttk.Combobox(r2, textvariable=self.pages_var, values=["All Pages", "1", "2", "3", "5", "10", "20"], width=12, state="readonly")
        pages_combo.pack(side=tk.LEFT, padx=5)

        self.headless_var = tk.BooleanVar(value=True)
        headless_check = ttk.Checkbutton(r2, text="Hide Browser (Headless)", variable=self.headless_var)
        headless_check.pack(side=tk.LEFT, padx=20)

        # Row 3: Output Excel Path
        r3 = tk.Frame(settings_group)
        r3.pack(fill=tk.X, pady=4)
        tk.Label(r3, text="Save Excel File:", font=("Segoe UI", 10), width=16, anchor="w").pack(side=tk.LEFT)
        default_dir = os.path.join(os.path.expanduser("~"), "Desktop")
        if not os.path.exists(default_dir):
            default_dir = os.getcwd()
        self.output_dir_var = tk.StringVar(value=default_dir)
        self.output_entry = ttk.Entry(r3, textvariable=self.output_dir_var, font=("Segoe UI", 9))
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        browse_btn = ttk.Button(r3, text="Browse...", command=self.browse_dir)
        browse_btn.pack(side=tk.LEFT)

        # Action Buttons
        btn_frame = tk.Frame(content_frame, bg=self.bg_color)
        btn_frame.pack(fill=tk.X, pady=8)

        self.start_btn = tk.Button(
            btn_frame, 
            text="▶ Start Scraping & Download Excel", 
            font=("Segoe UI", 11, "bold"), 
            bg="#28A745", 
            fg="white", 
            activebackground="#218838",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15, 
            pady=6,
            command=self.start_scraping_thread
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.open_file_btn = tk.Button(
            btn_frame, 
            text="📊 Open Excel File", 
            font=("Segoe UI", 10), 
            bg="#007BFF", 
            fg="white", 
            activebackground="#0069D9",
            activeforeground="white",
            relief=tk.FLAT,
            padx=10, 
            pady=6,
            state=tk.DISABLED,
            command=self.open_excel
        )
        self.open_file_btn.pack(side=tk.LEFT, padx=5)

        self.open_folder_btn = tk.Button(
            btn_frame, 
            text="📁 Open Folder", 
            font=("Segoe UI", 10), 
            bg="#6C757D", 
            fg="white", 
            relief=tk.FLAT,
            padx=10, 
            pady=6,
            state=tk.DISABLED,
            command=self.open_folder
        )
        self.open_folder_btn.pack(side=tk.LEFT, padx=5)

        # Progress Section
        progress_frame = tk.Frame(content_frame, bg=self.bg_color)
        progress_frame.pack(fill=tk.X, pady=(5, 5))

        self.status_lbl = tk.Label(
            progress_frame, 
            text="Ready. Enter district name and click Start.", 
            font=("Segoe UI", 9, "italic"), 
            fg="#495057", 
            bg=self.bg_color, 
            anchor="w"
        )
        self.status_lbl.pack(fill=tk.X)

        self.progress_bar = ttk.Progressbar(progress_frame, mode="determinate")
        self.progress_bar.pack(fill=tk.X, pady=(4, 0))

        # Log Console
        log_frame = ttk.LabelFrame(content_frame, text=" Activity Log ", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))

        self.log_text = tk.Text(log_frame, wrap=tk.WORD, font=("Consolas", 9), height=10, bg="#FFFFFF", fg="#212529")
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    def browse_dir(self):
        folder = filedialog.askdirectory(initialdir=self.output_dir_var.get())
        if folder:
            self.output_dir_var.set(folder)

    def append_log(self, message):
        self.root.after(0, self._append_log_sync, message)

    def _append_log_sync(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)

    def update_status(self, text):
        self.root.after(0, lambda: self.status_lbl.config(text=text))

    def update_progress(self, current_page, total_pages, records_count):
        def _sync():
            if total_pages and total_pages > 0:
                pct = int((current_page / total_pages) * 100)
                self.progress_bar["value"] = pct
            self.status_lbl.config(text=f"Scraping Page {current_page} of {total_pages}... ({records_count} records collected)")
        self.root.after(0, _sync)

    def start_scraping_thread(self):
        if self.is_running:
            return

        search_term = self.search_var.get().strip()
        if not search_term:
            messagebox.showwarning("Input Required", "Please enter a District or Search Keyword.")
            return

        out_dir = self.output_dir_var.get().strip()
        if not os.path.exists(out_dir):
            try:
                os.makedirs(out_dir, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Error", f"Cannot create folder: {e}")
                return

        pages_val = self.pages_var.get()
        max_pages = None
        if pages_val != "All Pages":
            try:
                max_pages = int(pages_val)
            except ValueError:
                max_pages = None

        headless = self.headless_var.get()

        # UI state updates
        self.is_running = True
        self.start_btn.config(state=tk.DISABLED, bg="#A0A0A0")
        self.open_file_btn.config(state=tk.DISABLED)
        self.open_folder_btn.config(state=tk.DISABLED)
        self.progress_bar["value"] = 0
        self.log_text.delete("1.0", tk.END)

        thread = threading.Thread(
            target=self.run_scraper, 
            args=(search_term, max_pages, headless, out_dir),
            daemon=True
        )
        thread.start()

    def run_scraper(self, search_term, max_pages, headless, out_dir):
        try:
            self.append_log(f"Starting scraper for: '{search_term}'...")
            
            records = scrape_gem_bids(
                search_term=search_term,
                max_pages=max_pages,
                headless=headless,
                progress_callback=self.update_progress,
                log_callback=self.append_log
            )

            if not records:
                self.append_log("No records found.")
                self.update_status(f"No bids found for '{search_term}'.")
                self.root.after(0, lambda: messagebox.showinfo("No Results", f"No bids found on GeM for '{search_term}'."))
            else:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_name = "".join(c if c.isalnum() else "_" for c in search_term.lower())
                filename = f"GeM_Bids_{safe_name}_{timestamp}.xlsx"
                out_path = os.path.join(out_dir, filename)

                self.append_log(f"Exporting {len(records)} bids to Excel: {filename}...")
                export_to_excel(records, out_path, search_term=search_term)

                self.output_file = out_path
                self.append_log("Export complete!")
                self.update_status(f"Done! {len(records)} bids saved to {filename}")

                def _on_success():
                    self.open_file_btn.config(state=tk.NORMAL)
                    self.open_folder_btn.config(state=tk.NORMAL)
                    self.progress_bar["value"] = 100
                    messagebox.showinfo("Success", f"Scraped {len(records)} bids successfully!\n\nFile saved at:\n{out_path}")

                self.root.after(0, _on_success)

        except Exception as e:
            err_msg = str(e)
            self.append_log(f"ERROR: {err_msg}")
            self.update_status("Error occurred during scraping.")
            self.root.after(0, lambda: messagebox.showerror("Error", f"Scraping failed:\n{err_msg}"))

        finally:
            self.is_running = False
            self.root.after(0, lambda: self.start_btn.config(state=tk.NORMAL, bg="#28A745"))

    def open_excel(self):
        if self.output_file and os.path.exists(self.output_file):
            try:
                os.startfile(self.output_file)
            except Exception as e:
                messagebox.showerror("Error", f"Could not open file: {e}")

    def open_folder(self):
        if self.output_file:
            folder = os.path.dirname(self.output_file)
        else:
            folder = self.output_dir_var.get()
        if os.path.exists(folder):
            try:
                os.startfile(folder)
            except Exception as e:
                messagebox.showerror("Error", f"Could not open folder: {e}")

def main():
    root = tk.Tk()
    app = GeMScraperApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
