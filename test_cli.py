#!/usr/bin/env python3
"""
CLI version to test the word counter without GUI (for headless testing)
"""

import os
from docx import Document
import csv
from datetime import datetime

def count_document(filepath):
    try:
        doc = Document(filepath)
        num_paragraphs = len(doc.paragraphs)
        num_pages = max(1, num_paragraphs // 3)

        word_count = 0
        char_count = 0
        char_count_no_spaces = 0

        for para in doc.paragraphs:
            text = para.text
            words = text.split()
            word_count += len(words)
            char_count += len(text)
            char_count_no_spaces += len(text.replace(" ", ""))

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
        print(f"Error processing {filepath}: {e}")
        return None

def find_word_files(folder, include_subfolders=True):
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

def generate_reports(results, input_folder):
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

        writer.writerow([])
        writer.writerow(['TOTALS', '', total_pages, total_words, total_chars, total_chars_no_spaces])

    return txt_filename, csv_filename

def main():
    input_folder = "test_documents"

    print(f"Processing Word documents in: {input_folder}")
    print("-" * 80)

    word_files = find_word_files(input_folder, include_subfolders=True)
    print(f"Found {len(word_files)} document(s)\n")

    results = []
    for i, filepath in enumerate(word_files, 1):
        filename = os.path.basename(filepath)
        print(f"[{i}/{len(word_files)}] {filename}")

        counts = count_document(filepath)
        if counts:
            results.append({
                'filename': filename,
                'filepath': filepath,
                'pages': counts['pages'],
                'words': counts['words'],
                'characters': counts['characters'],
                'characters_no_spaces': counts['characters_no_spaces']
            })
            print(f"  Pages: {counts['pages']}, Words: {counts['words']}, Chars: {counts['characters']}")

    if results:
        print("\n" + "-" * 80)
        txt_file, csv_file = generate_reports(results, input_folder)
        print(f"Text report: {txt_file}")
        print(f"CSV report: {csv_file}")

        total_pages = sum(r['pages'] for r in results)
        total_words = sum(r['words'] for r in results)
        total_chars = sum(r['characters'] for r in results)

        print("\n" + "=" * 80)
        print("TOTALS:")
        print(f"  Documents: {len(results)}")
        print(f"  Pages (est.): {total_pages}")
        print(f"  Words: {total_words}")
        print(f"  Characters: {total_chars}")
        print("=" * 80)

if __name__ == "__main__":
    main()
