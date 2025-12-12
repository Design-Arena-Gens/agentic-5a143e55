import os
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import threading
from docx import Document
import csv
from datetime import datetime

class WordCounterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Word Document Counter")
        self.root.geometry("800x600")
        self.root.resizable(True, True)

        # Variables
        self.input_folder = tk.StringVar()
        self.include_subfolders = tk.BooleanVar(value=True)
        self.is_processing = False

        self.setup_ui()

    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(4, weight=1)

        # Folder selection
        ttk.Label(main_frame, text="Input Folder:").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.input_folder, width=50).grid(row=0, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_folder).grid(row=0, column=2, padx=5)

        # Options
        ttk.Checkbutton(main_frame, text="Include Subfolders", variable=self.include_subfolders).grid(row=1, column=1, sticky=tk.W, pady=5)

        # Process button
        self.process_btn = ttk.Button(main_frame, text="Process Documents", command=self.process_documents)
        self.process_btn.grid(row=2, column=1, pady=10)

        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)

        # Output text area
        ttk.Label(main_frame, text="Processing Log:").grid(row=4, column=0, sticky=tk.NW, pady=5)
        self.output_text = scrolledtext.ScrolledText(main_frame, width=80, height=20, wrap=tk.WORD)
        self.output_text.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)

    def browse_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.input_folder.set(folder)

    def log(self, message):
        self.output_text.insert(tk.END, message + "\n")
        self.output_text.see(tk.END)
        self.root.update_idletasks()

    def count_document(self, filepath):
        try:
            doc = Document(filepath)

            # Count paragraphs (approximate pages - rough estimate)
            num_paragraphs = len(doc.paragraphs)
            # Rough estimate: ~30 lines per page, ~3 paragraphs per page
            num_pages = max(1, num_paragraphs // 3)

            # Count words and characters
            word_count = 0
            char_count = 0
            char_count_no_spaces = 0

            for para in doc.paragraphs:
                text = para.text
                words = text.split()
                word_count += len(words)
                char_count += len(text)
                char_count_no_spaces += len(text.replace(" ", ""))

            # Also count text in tables
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text = cell.text
                        words = text.split()
                        word_count += len(words)
                        char_count += len(text)
                        char_count_no_spaces += len(text.replace(" ", ""))

            return {
                'pages': num_pages,
                'words': word_count,
                'characters': char_count,
                'characters_no_spaces': char_count_no_spaces
            }
        except Exception as e:
            return None

    def find_word_files(self, folder, include_subfolders):
        word_files = []

        if include_subfolders:
            for root, dirs, files in os.walk(folder):
                for file in files:
                    if file.endswith(('.docx', '.doc')) and not file.startswith('~$'):
                        word_files.append(os.path.join(root, file))
        else:
            for file in os.listdir(folder):
                filepath = os.path.join(folder, file)
                if os.path.isfile(filepath) and file.endswith(('.docx', '.doc')) and not file.startswith('~$'):
                    word_files.append(filepath)

        return word_files

    def generate_reports(self, results, input_folder):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        # Generate text report
        txt_filename = os.path.join(input_folder, f"word_count_report_{timestamp}.txt")
        with open(txt_filename, 'w', encoding='utf-8') as f:
            f.write("=" * 80 + "\n")
            f.write("WORD DOCUMENT COUNT REPORT\n")
            f.write("=" * 80 + "\n")
            f.write(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Input Folder: {input_folder}\n")
            f.write(f"Total Documents Processed: {len(results)}\n")
            f.write("=" * 80 + "\n\n")

            total_pages = 0
            total_words = 0
            total_chars = 0
            total_chars_no_spaces = 0

            for result in results:
                f.write(f"File: {result['filename']}\n")
                f.write(f"  Path: {result['filepath']}\n")
                f.write(f"  Pages (est.): {result['pages']}\n")
                f.write(f"  Words: {result['words']}\n")
                f.write(f"  Characters (with spaces): {result['characters']}\n")
                f.write(f"  Characters (no spaces): {result['characters_no_spaces']}\n")
                f.write("-" * 80 + "\n")

                total_pages += result['pages']
                total_words += result['words']
                total_chars += result['characters']
                total_chars_no_spaces += result['characters_no_spaces']

            f.write("\n" + "=" * 80 + "\n")
            f.write("TOTALS\n")
            f.write("=" * 80 + "\n")
            f.write(f"Total Pages (est.): {total_pages}\n")
            f.write(f"Total Words: {total_words}\n")
            f.write(f"Total Characters (with spaces): {total_chars}\n")
            f.write(f"Total Characters (no spaces): {total_chars_no_spaces}\n")
            f.write("=" * 80 + "\n")

        # Generate CSV report
        csv_filename = os.path.join(input_folder, f"word_count_report_{timestamp}.csv")
        with open(csv_filename, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(['Filename', 'Filepath', 'Pages (est.)', 'Words', 'Characters (with spaces)', 'Characters (no spaces)'])

            total_pages = 0
            total_words = 0
            total_chars = 0
            total_chars_no_spaces = 0

            for result in results:
                writer.writerow([
                    result['filename'],
                    result['filepath'],
                    result['pages'],
                    result['words'],
                    result['characters'],
                    result['characters_no_spaces']
                ])

                total_pages += result['pages']
                total_words += result['words']
                total_chars += result['characters']
                total_chars_no_spaces += result['characters_no_spaces']

            # Add totals row
            writer.writerow([])
            writer.writerow(['TOTALS', '', total_pages, total_words, total_chars, total_chars_no_spaces])

        return txt_filename, csv_filename

    def process_documents_thread(self):
        try:
            input_folder = self.input_folder.get()

            if not input_folder or not os.path.isdir(input_folder):
                messagebox.showerror("Error", "Please select a valid input folder.")
                return

            self.log("Starting document processing...")
            self.log(f"Input folder: {input_folder}")
            self.log(f"Include subfolders: {self.include_subfolders.get()}")
            self.log("-" * 80)

            # Find all Word files
            word_files = self.find_word_files(input_folder, self.include_subfolders.get())
            self.log(f"Found {len(word_files)} Word document(s)")

            if not word_files:
                self.log("No Word documents found.")
                messagebox.showinfo("Info", "No Word documents found in the specified folder.")
                return

            self.log("-" * 80)

            # Process each file
            results = []
            for i, filepath in enumerate(word_files, 1):
                filename = os.path.basename(filepath)
                self.log(f"[{i}/{len(word_files)}] Processing: {filename}")

                counts = self.count_document(filepath)

                if counts:
                    results.append({
                        'filename': filename,
                        'filepath': filepath,
                        'pages': counts['pages'],
                        'words': counts['words'],
                        'characters': counts['characters'],
                        'characters_no_spaces': counts['characters_no_spaces']
                    })
                    self.log(f"  Pages: {counts['pages']}, Words: {counts['words']}, Chars: {counts['characters']}")
                else:
                    self.log(f"  ERROR: Failed to process file")

            self.log("-" * 80)

            # Generate reports
            if results:
                self.log("Generating reports...")
                txt_file, csv_file = self.generate_reports(results, input_folder)
                self.log(f"Text report saved: {os.path.basename(txt_file)}")
                self.log(f"CSV report saved: {os.path.basename(csv_file)}")

                # Calculate totals
                total_pages = sum(r['pages'] for r in results)
                total_words = sum(r['words'] for r in results)
                total_chars = sum(r['characters'] for r in results)

                self.log("-" * 80)
                self.log("TOTALS:")
                self.log(f"  Total Documents: {len(results)}")
                self.log(f"  Total Pages (est.): {total_pages}")
                self.log(f"  Total Words: {total_words}")
                self.log(f"  Total Characters: {total_chars}")
                self.log("-" * 80)
                self.log("Processing complete!")

                messagebox.showinfo("Success", f"Processing complete!\n\nProcessed {len(results)} document(s).\n\nReports saved in:\n{input_folder}")
            else:
                self.log("No documents were successfully processed.")
                messagebox.showwarning("Warning", "No documents were successfully processed.")

        except Exception as e:
            self.log(f"ERROR: {str(e)}")
            messagebox.showerror("Error", f"An error occurred: {str(e)}")
        finally:
            self.is_processing = False
            self.progress.stop()
            self.process_btn.config(state='normal')

    def process_documents(self):
        if self.is_processing:
            return

        self.is_processing = True
        self.process_btn.config(state='disabled')
        self.progress.start()
        self.output_text.delete(1.0, tk.END)

        # Run processing in separate thread
        thread = threading.Thread(target=self.process_documents_thread)
        thread.daemon = True
        thread.start()

def main():
    root = tk.Tk()
    app = WordCounterGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
