import os
import sys
import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.worksheet.cell_range import CellRange
from datetime import datetime
from num2words import num2words
import copy
import re

try:
    from PIL import Image as PILImage
except ImportError:
    print("Library Pillow tidak ditemukan. Jalankan: pip install pillow")
    sys.exit()

# =========================
# Utilitas Path
# =========================
def get_base_path():
    return getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))

# =========================
# Utilitas Excel
# =========================
def replace_in_sheet(ws, mapping: dict):
    """Ganti semua placeholder di sebuah worksheet berdasarkan mapping (substring replace)."""
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value:
                original = cell.value
                new_val = original
                for k, v in mapping.items():
                    if k in new_val:
                        new_val = new_val.replace(k, str(v))
                if new_val != original:
                    cell.value = new_val

    # proses nilai di sel merge (top-left saja)
    for merged_range in ws.merged_cells.ranges:
        tl = ws[merged_range.coord.split(':')[0]]
        if isinstance(tl.value, str) and tl.value:
            original = tl.value
            new_val = original
            for k, v in mapping.items():
                if k in new_val:
                    new_val = new_val.replace(k, str(v))
            if new_val != original:
                tl.value = new_val

PLACEHOLDER_PATTERN = re.compile(r"\[[A-Z0-9_/. \-]+\]")

def strip_remaining_placeholders_in_sheet(ws):
    """Hapus placeholder yang tersisa (yang tidak terisi) dari sheet."""
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value:
                cleaned = PLACEHOLDER_PATTERN.sub('', cell.value)
                cleaned = re.sub(r"\s{2,}", " ", cleaned)
                cleaned = cleaned.replace(' :', ':').replace(': :', ':').strip()
                if cleaned != cell.value:
                    cell.value = cleaned
    for merged_range in ws.merged_cells.ranges:
        tl = ws[merged_range.coord.split(':')[0]]
        if isinstance(tl.value, str) and tl.value:
            cleaned = PLACEHOLDER_PATTERN.sub('', tl.value)
            cleaned = re.sub(r"\s{2,}", " ", cleaned)
            cleaned = cleaned.replace(' :', ':').replace(': :', ':').strip()
            if cleaned != tl.value:
                tl.value = cleaned

# =========================
# Logika Pengisian Template
# =========================
def build_general_placeholders(general_data: dict, participants: list):
    penerima_utama = participants[0] if participants else {}

    total_harian = sum(p.get('harian', 0) for p in participants)
    total_penginapan = sum(p.get('penginapan', 0) for p in participants)
    total_transport = sum(p.get('transport', 0) for p in participants)
    grand_total = sum(p.get('total_person', 0) for p in participants)

    tgl_berangkat_utama = penerima_utama.get('tgl_berangkat')
    tgl_tiba_utama = penerima_utama.get('tgl_tiba')
    tgl_kembali_utama = penerima_utama.get('tgl_kembali')

    def fmt_dmy(d):
        return d.strftime('%d %B %Y') if isinstance(d, datetime) else ''

    mapping = {
        '[NOMOR]': general_data.get('no_bukti', ''),
        '[NAMA_PENERIMA]/[NIP]': f"{penerima_utama.get('nama', '')}/NIP. {penerima_utama.get('nip', '')}",
        '[GOL]': penerima_utama.get('golongan', ''),
        '[JABATAN]': penerima_utama.get('jabatan', ''),
        '[INSTANSI]': penerima_utama.get('instansi', ''),
        '[DESKRIPSI_PEMBAYARAN]': general_data.get('deskripsi', ''),
        '[KENDARAAN_DINAS]': general_data.get('alat_angkut', ''),
        '[TEMPAT_BERANGKAT]': general_data.get('tempat_berangkat', ''),
        '[TEMPAT_TUJUAN]': general_data.get('tempat_tujuan', ''),
        '[LAMA_PERJALANAN]': f"{penerima_utama.get('lama_hari', '')} ( {num2words(penerima_utama.get('lama_hari', 0), lang='id')} ) hari",
        '[AKUN]': general_data.get('akun', ''),
        '[KETERANGAN_LAIN]': general_data.get('keterangan_lain', ''),
        '[NAMA_PENERIMA]': penerima_utama.get('nama', ''),
        '[NIP_PENERIMA]': f"NIP. {penerima_utama.get('nip', '')}",
        '[MATA_ANGGARAN]': general_data.get('akun', ''),
        '[SUMBER_DANA]': general_data.get('sumber_dana', ''),
        '[PROGRAM_KEGIATAN]': general_data.get('program', ''),
        '[TANGGAL_LOKASI]': f"{general_data.get('lokasi', '')}, {datetime.now().strftime('%d %B %Y')}",
        '[JUMLAH_UANG]': f"Rp {grand_total:,}".replace(",", "."),
        '[JUMLAH_TERBILANG]': num2words(grand_total, lang='id').title() + " Rupiah",
        '[JUMLAH_UANG_HARIAN]': f"Rp {total_harian:,}".replace(",", "."),
        '[JUMLAH_UANG_PENGINAPAN]': f"Rp {total_penginapan:,}".replace(",", "."),
        '[JUMLAH_UANG_TRANSPORTASI]': f"Rp {total_transport:,}".replace(",", "."),
        '[TANGGAL_BERANGKAT_SPD]': fmt_dmy(tgl_berangkat_utama),
        '[TANGGAL_TIBA_SPD]': fmt_dmy(tgl_tiba_utama),
        '[TANGGAL_KEMBALI_SPD]': fmt_dmy(tgl_kembali_utama),
    }
    return mapping

def build_spd_indexed_placeholders(general_data: dict, participants: list, max_rows: int = 5):
    """Bangun placeholder bernomor untuk SPD Belakang & SPD Isi."""
    def fmt(d):
        return d.strftime('%d %B %Y') if isinstance(d, datetime) else ''

    mapping = {}
    for i in range(1, max_rows + 1):
        p = participants[i-1] if i-1 < len(participants) else {}
        mapping[f'[TEMPAT_BERANGKAT_{i}]'] = general_data.get('tempat_berangkat', '') if p else ''
        mapping[f'[TANGGAL_BERANGKAT_SPD_{i}]'] = fmt(p.get('tgl_berangkat')) if p else ''
        mapping[f'[TEMPAT_TUJUAN_{i}]'] = p.get('tujuan', '') if p else ''
        mapping[f'[JABATAN_SPD_{i}]'] = p.get('jabatan', '') if p else ''
        mapping[f'[NAMA_SPD_{i}]'] = p.get('nama', '') if p else ''
        mapping[f'[NIP_SPD_{i}]'] = p.get('nip', '') if p else ''
        mapping[f'[TANGGAL_TIBA_{i}]'] = fmt(p.get('tgl_tiba')) if p else ''
        mapping[f'[TANGGAL_KEMBALI_{i}]'] = fmt(p.get('tgl_kembali')) if p else ''
    return mapping

def process_spd_into_workbook(wb, general_data_spd, participants_spd, max_rows=5):
    """Isi SPD Belakang & SPD Isi (versi bernomor + per peserta) di workbook yang sudah dibuka."""
    if not (general_data_spd or participants_spd):
        return

    gen_spd = build_general_placeholders(general_data_spd, participants_spd)
    idx_map = build_spd_indexed_placeholders(general_data_spd, participants_spd, max_rows=max_rows)

    # Replace SPD Belakang & SPD Isi dengan general SPD + indexed
    if 'SPD Belakang' in wb.sheetnames:
        replace_in_sheet(wb['SPD Belakang'], {**gen_spd, **idx_map})

    if 'SPD Isi' in wb.sheetnames:
        replace_in_sheet(wb['SPD Isi'], {**gen_spd, **idx_map})

def add_logo_if_any(wb, base_path):
    logo_path = os.path.join(base_path, 'Picture1.png')
    if os.path.exists(logo_path):
        try:
            with PILImage.open(logo_path) as pil:
                w, h = pil.size
            scale = 0.3
            img = ExcelImage(logo_path)
            img.width = w * scale
            img.height = h * scale
            if 'Sbby' in wb.sheetnames:
                wb['Sbby'].add_image(copy.copy(img), 'A1')
            if 'SPDDepan' in wb.sheetnames:
                wb['SPDDepan'].add_image(copy.copy(img), 'A1')
        except Exception:
            pass

def process_spj_full(save_path, general_spj, participants_spj, base_path,
                     spd_general=None, spd_participants=None):
    """Buat 1 file gabungan: SPJ lengkap + SPD (Belakang & Isi)."""
    try:
        template = os.path.join(base_path, 'Template_SPJ_Lengkap.xlsx')
        if not os.path.exists(template):
            return False

        wb = openpyxl.load_workbook(template)

        # Map umum (untuk sheet selain SPD)
        gen_spj_map = build_general_placeholders(general_spj, participants_spj)

        # Map SPD (kalau tidak diisi, fallback ke SPJ)
        spd_general = spd_general or general_spj
        spd_participants = spd_participants or participants_spj
        gen_spd_map = build_general_placeholders(spd_general, spd_participants)

        # Replace beberapa sheet
        for s in wb.sheetnames:
            if s in ['SPDDepan', 'SPD Belakang', 'SPD Isi']:
                replace_in_sheet(wb[s], gen_spd_map)
            else:
                replace_in_sheet(wb[s], gen_spj_map)

        # SPD Isi dan Belakang
        process_spd_into_workbook(wb, spd_general, spd_participants, max_rows=5)

        # Bersihkan placeholder sisa
        for s in wb.sheetnames:
            strip_remaining_placeholders_in_sheet(wb[s])

        # Tambah logo
        add_logo_if_any(wb, base_path)

        wb.save(save_path)
        return True
    except Exception as e:
        print("Error:", e)
        return False

def process_spd_only(save_path, spd_general, spd_participants, base_path):
    """Buat file SPD-only (hanya sheet 'SPD Belakang' & 'SPD Isi')."""
    try:
        template = os.path.join(base_path, 'Template_SPJ_Lengkap.xlsx')
        if not os.path.exists(template):
            return False

        wb = openpyxl.load_workbook(template)

        # Isi SPD
        process_spd_into_workbook(wb, spd_general, spd_participants, max_rows=5)

        # Hapus sheet lain
        keep_names = ['SPD Belakang', 'SPD Isi']
        for s in list(wb.sheetnames):
            if s not in keep_names:
                wb.remove(wb[s])

        # Bersihkan placeholder
        for s in wb.sheetnames:
            strip_remaining_placeholders_in_sheet(wb[s])

        wb.save(save_path)
        return True
    except Exception as e:
        print("Error:", e)
        return False
