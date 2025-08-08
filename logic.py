import tkinter as tk
from tkinter import filedialog
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
import configparser
import logging
from tkinter.scrolledtext import ScrolledText

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Setup config for saving last used folder
config = configparser.ConfigParser()
CONFIG_FILE = 'app_config.ini'

# Load or initialize config
if os.path.exists(CONFIG_FILE):
    config.read(CONFIG_FILE)
if 'Settings' not in config:
    config['Settings'] = {'last_output_folder': ''}

# Format tanggal Indonesia kapital
def get_today_indonesia():
    bulan_indo = {
        "01": "JANUARI", "02": "FEBRUARI", "03": "MARET", "04": "APRIL",
        "05": "MEI", "06": "JUNI", "07": "JULI", "08": "AGUSTUS",
        "09": "SEPTEMBER", "10": "OKTOBER", "11": "NOVEMBER", "12": "DESEMBER"
    }
    now = datetime.now()
    tanggal = now.strftime('%d')
    bulan = bulan_indo[now.strftime('%m')]
    tahun = now.strftime('%Y')
    tanggal_file = now.strftime('%d-%m-%Y')
    return f"{tanggal} {bulan} {tahun}", tanggal_file

# Fungsi untuk cetak amplop
def generate_envelopes(df_ktp, df_kia, operator, output_dir_param=None):
    today_str, today_filename = get_today_indonesia()
    output_dir = output_dir_param if output_dir_param is not None else config['Settings']['last_output_folder']
    if not output_dir:
        # fallback to current working directory if none provided
        output_dir = os.getcwd()
        config['Settings']['last_output_folder'] = output_dir
        with open(CONFIG_FILE, 'w') as configfile:
            config.write(configfile)
    
    doc = Document()

    # Mengatur font default untuk seluruh dokumen menjadi Calibri
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)

    def create_envelope(doc_text, name, address, kecamatan, no_hp, is_last=False):
        # Tambahkan section baru untuk setiap amplop
        if len(doc.sections) > 0 and not is_first_entry():
            section = doc.add_section(WD_SECTION.NEW_PAGE)
        else:
            section = doc.sections[0]

        # Mengatur ukuran halaman amplop
        section.page_width = Cm(15)
        section.page_height = Cm(9)
        section.left_margin = Cm(1)
        section.right_margin = Cm(1)
        section.top_margin = Cm(1)
        section.bottom_margin = Cm(1)
        section.header_distance = Cm(1.25)
        section.footer_distance = Cm(1.25)

        # Header amplop
        header = doc.add_paragraph()
        header_run = header.add_run("DESA PERMATA ONLINE")
        header_run.font.size = Pt(14)
        header_run.font.bold = True
        header_run.font.name = 'Calibri'
        header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        header.paragraph_format.space_after = Pt(0)

        # Spacer
        spacer = doc.add_paragraph()
        spacer.add_run("\n" * 2)
        spacer.runs[0].font.size = Pt(10)
        spacer.paragraph_format.space_after = Pt(0)

        # Konten amplop: Penerima, Alamat, dll.
        content = doc.add_paragraph()
        kepada_run = content.add_run("KEPADA YTH:\n")
        kepada_run.font.size = Pt(10)
        kepada_run.font.name = 'Calibri'
        name_run = content.add_run(f"{name.upper()}\n")
        name_run.font.size = Pt(10)
        name_run.font.bold = True
        name_run.font.name = 'Calibri'
        content.add_run(f"{address.upper()}\n").font.size = Pt(10)
        content.add_run(f"KECAMATAN {kecamatan.upper()}\n").font.size = Pt(10)
        no_hp_run = content.add_run(f"NO HP: {str(no_hp).upper()}")
        no_hp_run.font.size = Pt(10)
        no_hp_run.font.bold = True
        no_hp_run.font.name = 'Calibri'
        content.add_run("\n")  # Add newline before document text
        
        # Format doc_text untuk tampilan lebih rapi
        font_size = 10
        total_length = len(doc_text.replace('\n', ''))
        if total_length > 60:
            font_size = 7
        elif total_length > 40:
            font_size = 8

        # Pisahkan doc_text menjadi baris
        lines = doc_text.split('\n')
        formatted_lines = []
        
        for line in lines:
            formatted_lines.append(line)

        doc_paragraph = doc.add_paragraph()
        for i, line in enumerate(formatted_lines):
            prefix = "DOKUMEN: - KTP " if "KTP" in line else "DOKUMEN: - KIA "
            names = line.replace("DOKUMEN: - KTP ", "").replace("DOKUMEN: - KIA ", "")
            spaces = " " * (len("DOKUMEN: - KIA ") - len(prefix)) if "KTP" in line else ""
            doc_run = doc_paragraph.add_run(f"{prefix}{spaces}{names.upper()}")
            doc_run.font.size = Pt(font_size)
            doc_run.font.name = 'Calibri'
            if i < len(lines) - 1:
                doc_paragraph.add_run('\n')
        
        doc_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        doc_paragraph.paragraph_format.space_after = Pt(0)
        
        # Pastikan setiap run dalam paragraf menggunakan Calibri
        for run in doc_paragraph.runs:
            if not run.font.name:
                run.font.name = 'Calibri'

    def is_first_entry():
        return len(doc.sections) == 1 and not doc.paragraphs

    # Identifikasi ALAMAT identik antara KTP dan KIA
    df_ktp = df_ktp.copy().reset_index(drop=True)
    df_kia = df_kia.copy().reset_index(drop=True)
    df_ktp["key"] = df_ktp["ALAMAT"] + "|" + df_ktp["KECAMATAN"]
    df_kia["key"] = df_kia["ALAMAT"] + "|" + df_kia["KECAMATAN"]
    duplicate_keys = set(df_ktp["key"]).intersection(set(df_kia["key"]))

    # Proses KTP: Hanya entri yang tidak duplikat dengan KIA
    df_ktp_unique = df_ktp[~df_ktp["key"].isin(duplicate_keys)].reset_index(drop=True)
    ktp_entries = []
    i = 0
    while i < len(df_ktp_unique):
        current_row = df_ktp_unique.iloc[i]
        current_alamat = current_row["ALAMAT"]
        nama_penerima = current_row["NAMA PENERIMA"]
        no_hp = current_row["NO HP"]
        kecamatan = current_row["KECAMATAN"]
        nama_list = [nama_penerima]
        j = i + 1
        while j < len(df_ktp_unique) and df_ktp_unique.iloc[j]["ALAMAT"] == current_alamat:
            nama_list.append(df_ktp_unique.iloc[j]["NAMA PENERIMA"])
            j += 1
        doc_text = f"DOKUMEN: - KTP {', '.join(nama_list)}"
        ktp_entries.append({
            "NAMA PENERIMA": nama_penerima,
            "ALAMAT": current_alamat,
            "KECAMATAN": kecamatan,
            "NO HP": no_hp,
            "DOC_TEXT": doc_text
        })
        i = j
    ktp_entries = sorted(ktp_entries, key=lambda x: x["KECAMATAN"])

    # Proses KIA dan KTP+KIA
    kia_entries = []
    for (nama, alamat, kecamatan), group in df_kia[~df_kia["key"].isin(duplicate_keys)].groupby(["NAMA PENERIMA", "ALAMAT", "KECAMATAN"]):
        anak_names = list(group["NAMA ANAK"].dropna())
        doc_text = f"DOKUMEN: - KIA {', '.join(anak_names)}"
        first_row = group.iloc[0]
        kia_entries.append({
            "NAMA PENERIMA": nama,
            "ALAMAT": alamat,
            "KECAMATAN": kecamatan,
            "NO HP": first_row["NO HP"],
            "DOC_TEXT": doc_text
        })

    for key in duplicate_keys:
        alamat, kecamatan = key.split("|")
        ktp_group = df_ktp[df_ktp["key"] == key].reset_index(drop=True)
        kia_group = df_kia[df_kia["key"] == key]
        ktp_names = list(ktp_group["NAMA PENERIMA"])
        anak_names = list(kia_group["NAMA ANAK"].dropna())
        nama_penerima = ktp_group.iloc[0]["NAMA PENERIMA"] if not ktp_group.empty else kia_group.iloc[0]["NAMA PENERIMA"]
        doc_parts = []
        if ktp_names:
            doc_parts.append(f"DOKUMEN: - KTP {', '.join(ktp_names)}")
        if anak_names:
            doc_parts.append(f"DOKUMEN: - KIA {', '.join(anak_names)}")
        doc_text = '\n'.join(doc_parts)
        first_kia_row = kia_group.iloc[0]
        kia_entries.append({
            "NAMA PENERIMA": nama_penerima,
            "ALAMAT": alamat,
            "KECAMATAN": kecamatan,
            "NO HP": first_kia_row["NO HP"],
            "DOC_TEXT": doc_text
        })
    kia_entries = sorted(kia_entries, key=lambda x: x["KECAMATAN"])

    total_entries = len(ktp_entries) + len(kia_entries)
    current_entry = 0

    for row in ktp_entries:
        current_entry += 1
        create_envelope(row["DOC_TEXT"], row["NAMA PENERIMA"], row["ALAMAT"], row["KECAMATAN"], row["NO HP"], is_last=(current_entry == total_entries))

    for row in kia_entries:
        current_entry += 1
        create_envelope(row["DOC_TEXT"], row["NAMA PENERIMA"], row["ALAMAT"], row["KECAMATAN"], row["NO HP"], is_last=(current_entry == total_entries))

    filename = os.path.join(output_dir, f"Amplop_{operator}_{today_filename}.docx")
    doc.save(filename)
    logger.info(f"Amplop disimpan: {filename}")
    return filename

# Ekspor ke Excel
def export_output(df_ktp, df_kia, operator, output_dir_param=None):
    today_str, today_filename = get_today_indonesia()
    output_dir = output_dir_param if output_dir_param is not None else config['Settings']['last_output_folder']
    if not output_dir:
        # fallback to current working directory
        output_dir = os.getcwd()
        config['Settings']['last_output_folder'] = output_dir
        with open(CONFIG_FILE, 'w') as configfile:
            config.write(configfile)

    wb = Workbook()
    ws = wb.active
    ws.title = "BA"

    kecamatan_set = set(df_ktp['KECAMATAN'].unique()).union(set(df_kia['KECAMATAN'].unique()))
    nama_kecamatan = ' - '.join(sorted(kecamatan_set))
    title = f"BA DESA PERMATA ONLINE KECAMATAN {nama_kecamatan.upper()} {today_str}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    cell_title = ws.cell(row=1, column=1, value=title)
    cell_title.font = Font(size=12, bold=True)
    cell_title.alignment = Alignment(horizontal="center", vertical="center")

    bold_font = Font(bold=True, size=9)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                        top=Side(style='thin'), bottom=Side(style='thin'))
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=False)

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True

    def write_section(start_row, header, data, doc_type):
        ws.row_dimensions[start_row].height = 20
        for col_num, col_name in enumerate(header, 1):
            cell = ws.cell(row=start_row, column=col_num, value=col_name)
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border

        max_lengths = [0] * len(header)
        text_columns = ["NIK", "NO HP", "NIK ANAK"]
        row_num = start_row
        for row_data in data.itertuples(index=False):
            for col_num, value in enumerate(row_data, 0):
                if pd.notna(value):
                    cell_str = str(value).replace('\n', ' ')
                    max_lengths[col_num] = max(max_lengths[col_num], len(cell_str))

        data_font_size = 8
        if any(length > 60 for length in max_lengths):
            data_font_size = 6
        elif any(length > 40 for length in max_lengths):
            data_font_size = 7
        data_font = Font(size=data_font_size)

        for row_num, row_data in enumerate(data.itertuples(index=False), start=start_row + 1):
            ws.row_dimensions[row_num].height = 15
            cell = ws.cell(row=row_num, column=1, value=row_num - start_row)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align
            cell = ws.cell(row=row_num, column=2, value=doc_type)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align
            for col_num, value in enumerate(row_data, 3):
                cell = ws.cell(row=row_num, column=col_num)
                cell.font = data_font
                if header[col_num - 1] in text_columns:
                    cell.number_format = '@'
                    cell.value = str(value).strip().replace('.0', '') if pd.notna(value) else ""
                else:
                    cell.value = value
                cell.border = thin_border
                cell.alignment = left_align if header[col_num - 1] in ["NAMA PENERIMA", "ALAMAT", "NAMA ANAK"] else center_align

        return row_num + 1 if data.shape[0] > 0 else start_row + 1, max_lengths

    df_ktp = df_ktp.copy()
    df_kia = df_kia.copy()
    df_ktp['original_index'] = df_ktp.index
    df_kia['original_index'] = df_kia.index
    df_ktp = df_ktp.sort_values(by=['KECAMATAN', 'original_index'])
    df_kia = df_kia.sort_values(by=['KECAMATAN', 'original_index'])
    df_ktp = df_ktp.drop(columns=['original_index'])
    df_kia = df_kia.drop(columns=['original_index'])

    row = 3
    ktp_header = ["NO", "ITEM", "NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]
    next_row, ktp_max_lengths = write_section(row, ktp_header, df_ktp, "KTP")

    row = next_row + 1
    kia_header = ["NO", "ITEM", "NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]
    next_row, kia_max_lengths = write_section(row, kia_header, df_kia, "KIA")

    column_widths = {
        'A': 3,
        'B': 5,
        'D': 15,
        'F': 15,
        'G': 10,
        'H': 12
    }
    autofit_columns = ["NAMA PENERIMA", "ALAMAT", "NAMA ANAK"]
    for col_num, col_name in enumerate(kia_header, 1):
        col_letter = get_column_letter(col_num)
        if col_name in autofit_columns:
            max_length = max(ktp_max_lengths[col_num-3] if col_num-3 < len(ktp_max_lengths) else 0,
                           kia_max_lengths[col_num-3] if col_num-3 < len(kia_max_lengths) else 0)
            ws.column_dimensions[col_letter].width = min(max_length * 1.1, 30)
        elif col_letter in column_widths:
            ws.column_dimensions[col_letter].width = column_widths[col_letter]

    filename = os.path.join(output_dir, f"BA_{operator}_{today_filename}.xlsx")
    wb.save(filename)
    logger.info(f"File BA disimpan: {filename}")
    return filename

# Proses file
def process_file(file_path, operator_selected):
    xls = pd.ExcelFile(file_path)
    df_ktp = xls.parse("KTP")
    df_kia = xls.parse("KIA")
    df_ktp = df_ktp[df_ktp["OPERATOR"] == operator_selected]
    df_kia = df_kia[df_kia["OPERATOR"] == operator_selected]

    df_ktp["NIK"] = df_ktp["NIK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_ktp["NO HP"] = df_ktp["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NIK ANAK"] = df_kia["NIK ANAK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NO HP"] = df_kia["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")

    df_ktp_out = df_ktp[["NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]]
    df_kia_out = df_kia[["NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]]
    output_file = export_output(df_ktp_out, df_kia_out, operator_selected)
    return output_file, df_ktp_out, df_kia_out

# GUI functions with ttkbootstrap
def browse_file():
    """Opens a file dialog and populates the operator dropdown."""
    file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xlsm")])
    if file_path:
        try:
            xls = pd.ExcelFile(file_path)
            if "KTP" in xls.sheet_names and "OPERATOR" in xls.parse("KTP").columns:
                df_ktp = xls.parse("KTP")
                operators = sorted(df_ktp["OPERATOR"].dropna().unique())
                operator_dropdown['values'] = operators
                operator_dropdown.current(0)
                operator_dropdown.file_path = file_path
                update_status("File berhasil dimuat. Silakan pilih operator.")
                logger.info(f"File Excel dimuat: {file_path}")
                for button in action_buttons:
                    button.config(state="enabled")
            else:
                update_status("Error: File Excel harus memiliki sheet 'KTP' dan kolom 'OPERATOR'.")
                logger.error("File Excel tidak valid: tidak ada sheet KTP atau kolom OPERATOR")
                reset_gui()
        except Exception as e:
            update_status(f"Error saat memuat file: {e}")
            logger.error(f"Error saat memuat file: {e}")
            reset_gui()

def select_output_folder():
    """Allows user to select output folder."""
    folder = filedialog.askdirectory(title="Pilih Folder Output")
    if folder:
        config['Settings']['last_output_folder'] = folder
        with open(CONFIG_FILE, 'w') as configfile:
            config.write(configfile)
        update_status(f"Folder output diatur: {folder}")
        logger.info(f"Folder output diatur: {folder}")

def generate_ba():
    """Generates the BA Excel file."""
    file_path = getattr(operator_dropdown, 'file_path', None)
    operator = operator_dropdown.get()
    if file_path and operator:
        update_status("Membuat file BA...")
        logger.info(f"Memulai pembuatan file BA untuk operator: {operator}")
        try:
            output_file, _, _ = process_file(file_path, operator)
            if output_file:
                update_status(f"File BA disimpan: {output_file}", "success")
            else:
                update_status("Pembuatan file BA dibatalkan: Tidak ada folder output", "danger")
        except Exception as e:
            update_status(f"Error saat membuat file BA: {e}", "danger")
            logger.error(f"Error saat membuat file BA: {e}")

def generate_envelope_action():
    """Generates the envelope Word document."""
    file_path = getattr(operator_dropdown, 'file_path', None)
    operator = operator_dropdown.get()
    if file_path and operator:
        update_status("Membuat amplop...")
        logger.info(f"Memulai pembuatan amplop untuk operator: {operator}")
        try:
            _, df_ktp, df_kia = process_file(file_path, operator)
            output_file = generate_envelopes(df_ktp, df_kia, operator)
            if output_file:
                update_status(f"Amplop disimpan: {output_file}", "success")
            else:
                update_status("Pembuatan amplop dibatalkan: Tidak ada folder output", "danger")
        except Exception as e:
            update_status(f"Error saat membuat amplop: {e}", "danger")
            logger.error(f"Error saat membuat amplop: {e}")

def update_status(message, bootstyle="info"):
    """Updates the status label with a new message and style."""
    status_label.config(text=message, bootstyle=bootstyle)
    log_text.insert(tk.END, f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - {message}\n")
    log_text.see(tk.END)
    root.update_idletasks()

def reset_gui():
    """Resets the GUI to its initial state."""
    operator_dropdown['values'] = []
    operator_dropdown.set("")
    operator_dropdown.file_path = None
    for button in action_buttons:
        button.config(state="disabled")
    logger.info("GUI direset ke keadaan awal")

# GUI setup using ttkbootstrap
root = ttk.Window(themename="superhero")
root.title("Aplikasi Otomasi Dokumen Desa Permata")
root.geometry("600x400")
root.resizable(False, False)

# Main frame with padding
main_frame = ttk.Frame(root, padding=25)
main_frame.pack(fill=BOTH, expand=YES)

# Title label
title_label = ttk.Label(main_frame, text="Otomasi Dokumen Desa Permata", font=('Helvetica', 20, 'bold'), bootstyle="primary")
title_label.pack(pady=(0, 20))

# Frame for file selection and operator dropdown
input_frame = ttk.Frame(main_frame)
input_frame.pack(pady=10, fill=X)

# File selection button
browse_button = ttk.Button(input_frame, text="Pilih File Excel", command=browse_file, bootstyle="info, outline")
browse_button.pack(side=LEFT, padx=(0, 10), fill=X, expand=YES)

# Operator dropdown
operator_label = ttk.Label(input_frame, text="Pilih Operator:", bootstyle="inverse-primary")
operator_label.pack(side=LEFT, padx=(10, 5))
operator_dropdown = ttk.Combobox(input_frame, state="readonly", width=15)
operator_dropdown.pack(side=LEFT, fill=X, expand=YES)
operator_dropdown.file_path = None

# Output folder button
folder_button = ttk.Button(input_frame, text="Pilih Folder Output", command=select_output_folder, bootstyle="warning, outline")
folder_button.pack(side=LEFT, padx=(10, 0), fill=X, expand=YES)

# Frame for action buttons
button_frame = ttk.Frame(main_frame)
button_frame.pack(pady=10, fill=X)

# Action buttons
generate_ba_button = ttk.Button(button_frame, text="Generate BA", command=generate_ba, bootstyle="success")
generate_ba_button.pack(side=LEFT, padx=(0, 10), fill=X, expand=YES)

generate_envelope_button = ttk.Button(button_frame, text="Cetak Amplop", command=generate_envelope_action, bootstyle="primary")
generate_envelope_button.pack(side=LEFT, fill=X, expand=YES)

# Store buttons in a list to manage their state
action_buttons = [generate_ba_button, generate_envelope_button]
for button in action_buttons:
    button.config(state="disabled")

# Status label
status_label = ttk.Label(main_frame, text="Silakan pilih file Excel untuk memulai.", bootstyle="info, inverse", wraplength=500)
status_label.pack(pady=10, fill=X)

# Log display
log_frame = ttk.Frame(main_frame)
log_frame.pack(pady=10, fill=BOTH, expand=YES)
log_text = ScrolledText(log_frame, height=5, wrap=tk.WORD, state='normal')
log_text.pack(fill=BOTH, expand=YES)
log_text.insert(tk.END, f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - Aplikasi dimulai\n")

# Configure logging to show in GUI
class TextHandler(logging.Handler):
    def __init__(self, text_widget):
        logging.Handler.__init__(self)
        self.text_widget = text_widget

    def emit(self, record):
        msg = self.format(record)
        self.text_widget.insert(tk.END, f"{msg}\n")
        self.text_widget.see(tk.END)

logger.addHandler(TextHandler(log_text))

root.mainloop()