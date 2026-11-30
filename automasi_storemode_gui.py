import os
import sys
import csv
import json
import time
import queue
import shutil
import tempfile
import threading
import subprocess
import importlib.util
from datetime import datetime


def _pastikan_library():
    perlu = {
        'openpyxl': 'openpyxl', 'xlrd': 'xlrd', 'pyautogui': 'pyautogui', 'pyperclip': 'pyperclip',
        'pygetwindow': 'pygetwindow', 'keyboard': 'keyboard', 'PIL': 'pillow', 'pytesseract': 'pytesseract',
    }
    kurang = [pip for mod, pip in perlu.items() if importlib.util.find_spec(mod) is None]
    if not kurang:
        return
    print(f"[*] Memasang library yang belum ada: {', '.join(kurang)} ...")
    try:
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', *kurang])
    except Exception as e:
        print(f"[!] Gagal memasang otomatis ({e}). Jalankan manual: pip install {' '.join(kurang)}")


_pastikan_library()

import urllib.request
import urllib.error
import pyautogui
import pyperclip
import keyboard
import pygetwindow as gw
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import ImageStat, ImageOps

try:
    import pytesseract
except ImportError:
    pytesseract = None

try:
    import winsound
except ImportError:
    winsound = None

APP_TITLE = "Automasi Panel by Adi Nurputra"
WSA_KEYWORDS = ['Storemode', 'ruparupa', 'WsaClient']
STOP_KEY = 'esc'
PAUSE_KEY = 'f9'

FOLDER = r'D:\macro'
KALIBRASI_FILE = os.path.join(FOLDER, 'kalibrasi.json')
PENGATURAN_FILE = os.path.join(FOLDER, 'pengaturan_aplikasi.json')
HISTORY_FILE = os.path.join(FOLDER, 'history_input.csv')
PROGRES_FILE = os.path.join(FOLDER, 'progres_terakhir.json')
NIK_FILE = os.path.join(FOLDER, 'nik_state.json')
MAKS_HISTORY_DITAMPILKAN = 200
MAKS_BARIS_LOG = 300

PRESET_VERSI = 2

PRESET = {
    'aman': {
        'metode_input': 'ketik_langsung', 'interval_ketik': 0.05, 'delay_clipboard': 0.35, 'jeda_kolom': 1.0,
        'delay_countdown': 3.0, 'delay_load_sku': 2.5, 'delay_after_submit': 3.0,
        'max_retry_fokus': 3, 'delay_retry_fokus': 1.0, 'max_retry_sku': 3, 'delay_retry_sku': 1.5,
    },
    'seimbang': {
        'metode_input': 'clipboard', 'interval_ketik': 0.05, 'delay_clipboard': 0.2, 'jeda_kolom': 0.5,
        'delay_countdown': 3.0, 'delay_load_sku': 1.8, 'delay_after_submit': 1.3,
        'max_retry_fokus': 3, 'delay_retry_fokus': 1.0, 'max_retry_sku': 3, 'delay_retry_sku': 1.5,
    },
    'cepat': {
        'metode_input': 'clipboard', 'interval_ketik': 0.03, 'delay_clipboard': 0.15, 'jeda_kolom': 0.35,
        'delay_countdown': 2.0, 'delay_load_sku': 1.2, 'delay_after_submit': 1.3,
        'max_retry_fokus': 3, 'delay_retry_fokus': 0.5, 'max_retry_sku': 3, 'delay_retry_sku': 1.0,
    },
}

PRESET_INFO = {
    'aman': ('Aman', '\u2248 8-10 detik/SKU',
             "Ketik langsung karakter demi karakter, tunggu cari SKU 2.5 dtk & setelah Submit 3.0 dtk. "
             "Paling stabil."),
    'seimbang': ('Seimbang', '\u2248 4-5 detik/SKU',
                 "Input via clipboard, tunggu cari SKU 1.8 dtk lalu langsung isi Request Stock, tunggu setelah "
                 "Submit 1.3 dtk. Jeda kecil antar aksi di tiap kolom dipangkas 50%."),
    'cepat': ('Cepat', '\u2248 3-4 detik/SKU',
              "Input via clipboard, tunggu cari SKU 1.2 dtk & setelah Submit 1.3 dtk, jeda kecil antar aksi "
              "dipangkas 65%. Hanya untuk perangkat yang sudah terbukti cepat & stabil; cek Riwayat setelah selesai."),
}

DEFAULT_CFG = {
    'excel_file': r'D:\macro\data_request.xlsx',
    'kolom_sku': 'SKU',
    'kolom_req': 'Request Stock',
    'default_qty': '10',
    'exe_path': r"C:\Users\mgra302\AppData\Local\Microsoft\WindowsApps\MicrosoftCorporationII.WindowsSubsystemForAndroid_8wekyb3d8bbwe\WsaClient.exe",
    'launch_uri': "wsa://com.ruparupa.storemode.android",
    'window_title': '',
    'mode_kecepatan': 'aman',
    'ronde_ulang': 2,
    'retry_isi': 1,
    'versi_preset': PRESET_VERSI,
    'verifikasi_clipboard': True,
    'telegram_aktif': False,
    'telegram_token': '',
    'telegram_chat_id': '',
    'telegram_chat_tambahan': '',
    'telegram_interval': 10,
    'telegram_notif_gagal': True,
    'verifikasi_submit': True,
    'timeout_verifikasi': 6.0,
    'ambang_abu': 40.0,
    'kata_sukses': 'success,berhasil,sukses',
    'kata_gagal': 'gagal,failed,error,invalid',
    'tesseract_cmd': r'C:\Program Files\Tesseract-OCR\tesseract.exe',
    'ganti_nik_aktif': False,
    'ganti_nik_tiap': 300,
    'nik_ulang': False,
    'kolom_nik': 'NIK',
    'kolom_password': 'Password',
    'sheet_nik': '',
    'delay_halaman': 1.5,
    'timeout_halaman': 8.0,
    'scroll_metode': 'roda',
    'scroll_jumlah': 8,
}
DEFAULT_CFG.update(PRESET['aman'])
KUNCI_SIMPAN = list(DEFAULT_CFG.keys())

CFG = dict(DEFAULT_CFG)

KAL_DEFAULT = {
    'POS_CARI_SKU': (0.50, 0.25),
    'POS_REQ_STOCK': (0.67, 0.48),
    'POS_SUBMIT': (0.50, 0.57),
    'REGION_NOTIF': (0.0, 0.0, 1.0, 1.0),
    'POS_BACK': (0.095, 0.088),
    'POS_PROFIL': (0.895, 0.090),
    'POS_SCROLL': (0.50, 0.60),
    'POS_LOGOUT': (0.494, 0.883),
    'POS_LOGIN_NIK': (0.50, 0.528),
    'POS_LOGIN_PASS': (0.50, 0.600),
    'POS_LOGIN_BTN': (0.50, 0.740),
    'POS_HEADSET': (0.099, 0.090),
    'POS_MENU_REQSTOCK': (0.50, 0.30),
}
KAL = dict(KAL_DEFAULT)

stop_event = threading.Event()
pause_event = threading.Event()
Q = queue.Queue()

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.1

RUN = {'status': 'siap', 'total': 0, 'nomor': 0, 'sku': '-', 'sukses': 0, 'proses': 0, 'ronde': 0,
       'gagal': [], 'permanen': [], 'ragu': [], 'mulai': None, 'akhir': None, 'alasan': '', 'mode': '', 'nik': ''}


def log(teks, level='INFO'):
    Q.put(('log', (level, str(teks))))


def terapkan_preset(nama):
    p = PRESET.get(nama)
    if p:
        CFG.update(p)
        CFG['mode_kecepatan'] = nama


def _pastikan_folder(path_file):
    folder = os.path.dirname(path_file)
    if folder and not os.path.exists(folder):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception as e:
            log(f"Gagal membuat folder '{folder}': {e}", 'ERROR')
            return False
    return True


def muat_pengaturan():
    data = {}
    if os.path.exists(PENGATURAN_FILE):
        try:
            with open(PENGATURAN_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception as e:
            log(f"Gagal membaca file pengaturan: {e}", 'WARN')
            data = {}
    mode = data.get('mode_kecepatan', 'aman')
    terapkan_preset(mode if mode in PRESET else 'aman')
    versi_lama = bool(data) and int(data.get('versi_preset', 0) or 0) < PRESET_VERSI
    kunci_preset = set(PRESET['aman'].keys())
    for k in KUNCI_SIMPAN:
        if versi_lama and k in kunci_preset:
            continue
        if k in data and data[k] is not None:
            try:
                CFG[k] = type(DEFAULT_CFG[k])(data[k])
            except (TypeError, ValueError):
                pass
    if CFG['mode_kecepatan'] not in PRESET:
        CFG['mode_kecepatan'] = 'aman'
    CFG['versi_preset'] = PRESET_VERSI
    if data:
        log("Pengaturan tersimpan berhasil dimuat."
            + (" Nilai delay mode diperbarui ke versi terbaru." if versi_lama else ""))


def simpan_pengaturan():
    if not _pastikan_folder(PENGATURAN_FILE):
        return False
    try:
        with open(PENGATURAN_FILE, 'w', encoding='utf-8') as f:
            json.dump({k: CFG[k] for k in KUNCI_SIMPAN}, f, indent=2, ensure_ascii=False)
        return True
    except Exception as e:
        log(f"Gagal menyimpan pengaturan: {e}", 'ERROR')
        return False


def reset_pengaturan():
    CFG.clear()
    CFG.update(DEFAULT_CFG)
    return simpan_pengaturan()


def muat_kalibrasi():
    if not os.path.exists(KALIBRASI_FILE):
        return
    try:
        with open(KALIBRASI_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        for nama, default in KAL_DEFAULT.items():
            if nama in data and len(data[nama]) == len(default):
                KAL[nama] = tuple(float(x) for x in data[nama])
        log("Kalibrasi custom berhasil dimuat.")
    except Exception as e:
        log(f"Gagal membaca file kalibrasi: {e}", 'WARN')


def simpan_kalibrasi_gabungan(hasil_baru):
    data = {}
    if os.path.exists(KALIBRASI_FILE):
        try:
            with open(KALIBRASI_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception:
            data = {}
    data.update(hasil_baru)
    if not _pastikan_folder(KALIBRASI_FILE):
        return False
    try:
        with open(KALIBRASI_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
        return True
    except Exception as e:
        log(f"Gagal menyimpan kalibrasi: {e}", 'ERROR')
        return False


def reset_kalibrasi():
    KAL.update(KAL_DEFAULT)
    if os.path.exists(KALIBRASI_FILE):
        try:
            os.remove(KALIBRASI_FILE)
        except Exception as e:
            log(f"Gagal menghapus file kalibrasi: {e}", 'ERROR')


def simpan_history(sku, qty, status):
    _pastikan_folder(HISTORY_FILE)
    tulis_header = not os.path.exists(HISTORY_FILE)
    try:
        with open(HISTORY_FILE, 'a', newline='', encoding='utf-8') as f:
            w = csv.writer(f)
            if tulis_header:
                w.writerow(['Waktu', 'SKU', 'Request Stock', 'Status'])
            w.writerow([datetime.now().strftime('%Y-%m-%d %H:%M:%S'), sku, qty, status])
    except Exception as e:
        log(f"Gagal menyimpan history: {e}", 'WARN')


def muat_history_terakhir(maks=MAKS_HISTORY_DITAMPILKAN):
    if not os.path.exists(HISTORY_FILE):
        return []
    try:
        with open(HISTORY_FILE, 'r', newline='', encoding='utf-8') as f:
            semua = list(csv.reader(f))
        if not semua:
            return []
        data = semua[1:] if semua[0] and semua[0][0] == 'Waktu' else semua
        return data[-maks:]
    except Exception as e:
        log(f"Gagal membaca history: {e}", 'WARN')
        return []


def hapus_history_disk():
    if not os.path.exists(HISTORY_FILE):
        return True
    try:
        os.remove(HISTORY_FILE)
        return True
    except Exception as e:
        log(f"Gagal menghapus file history: {e}", 'ERROR')
        return False


def simpan_progres(sudah, total, sku_terakhir):
    if not _pastikan_folder(PROGRES_FILE):
        return
    try:
        with open(PROGRES_FILE, 'w', encoding='utf-8') as f:
            json.dump({'sudah_diproses': sudah, 'total': total, 'sku_terakhir': sku_terakhir,
                       'waktu': datetime.now().strftime('%Y-%m-%d %H:%M:%S')}, f, indent=2)
    except Exception as e:
        log(f"Gagal menyimpan progres: {e}", 'WARN')


def muat_progres():
    if not os.path.exists(PROGRES_FILE):
        return None
    try:
        with open(PROGRES_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def hapus_progres():
    if os.path.exists(PROGRES_FILE):
        try:
            os.remove(PROGRES_FILE)
        except Exception:
            pass


def format_clean(val, default=""):
    if val is None:
        return str(default)
    if isinstance(val, float):
        if val != val:
            return str(default)
        if val.is_integer():
            val = int(val)
    s_ = str(val).strip()
    if s_.lower() in ('', 'nan', 'none', 'nat'):
        return str(default)
    if s_.endswith('.0') and s_[:-2].isdigit():
        s_ = s_[:-2]
    return s_


def _baca_baris_excel(path):
    """Baca semua baris sheet pertama tanpa pandas: .xls lewat xlrd, selain itu lewat openpyxl (read-only)."""
    if path.lower().endswith('.xls'):
        import xlrd
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        return [sh.row_values(r) for r in range(sh.nrows)]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [list(row) for row in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()


def muat_data_excel():
    """Return list[(sku, qty)]. Nama kolom dirapikan & tidak peka huruf besar-kecil; angka Excel
    dibersihkan dari '.0'; tetap terbaca walau file sedang dibuka di Excel (dibaca dari salinan)."""
    path = CFG['excel_file']
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    try:
        mentah = _baca_baris_excel(path)
    except PermissionError:
        tmp = os.path.join(tempfile.gettempdir(), 'automasi_salinan' + os.path.splitext(path)[1])
        shutil.copy2(path, tmp)
        mentah = _baca_baris_excel(tmp)
    if not mentah:
        raise KeyError(CFG['kolom_sku'])
    header = [str(c).strip().lower() if c is not None else '' for c in mentah[0]]

    def idx(nama):
        n = nama.strip().lower()
        return header.index(n) if n in header else None

    i_sku = idx(CFG['kolom_sku'])
    if i_sku is None:
        raise KeyError(CFG['kolom_sku'])
    i_req = idx(CFG['kolom_req'])
    hasil = []
    for row in mentah[1:]:
        sku = format_clean(row[i_sku] if i_sku < len(row) else None)
        if not sku:
            continue
        qty = format_clean(row[i_req] if (i_req is not None and i_req < len(row)) else None, CFG['default_qty'])
        hasil.append((sku, qty))
    return hasil


def _baca_sheets(path):
    """Semua sheet: list[(nama_sheet, list_baris)]. .xls lewat xlrd, selain itu lewat openpyxl (read-only)."""
    if path.lower().endswith('.xls'):
        import xlrd
        wb = xlrd.open_workbook(path)
        return [(sh.name, [sh.row_values(r) for r in range(sh.nrows)]) for sh in wb.sheets()]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [(ws.title, [list(row) for row in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    finally:
        wb.close()


def muat_data_nik():
    """Return list[(nik, password)] dari Excel. Kolom dicari di sheet pertama; bila tidak ada, di sheet lain
    (atau sheet bernama sesuai pengaturan 'sheet_nik'). Password TIDAK pernah ditulis ke log."""
    path = CFG['excel_file']
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    try:
        sheets = _baca_sheets(path)
    except PermissionError:
        tmp = os.path.join(tempfile.gettempdir(), 'automasi_salinan_nik' + os.path.splitext(path)[1])
        shutil.copy2(path, tmp)
        sheets = _baca_sheets(tmp)
    khusus = CFG['sheet_nik'].strip().lower()
    if khusus:
        sheets = [sh for sh in sheets if sh[0].strip().lower() == khusus]
    kn, kp = CFG['kolom_nik'].strip().lower(), CFG['kolom_password'].strip().lower()
    for _nama, rows in sheets:
        if not rows:
            continue
        header = [str(c).strip().lower() if c is not None else '' for c in rows[0]]
        if kn not in header:
            continue
        i_n = header.index(kn)
        i_p = header.index(kp) if kp in header else None
        hasil = []
        for row in rows[1:]:
            nik = format_clean(row[i_n] if i_n < len(row) else None)
            if not nik:
                continue
            pw = format_clean(row[i_p] if (i_p is not None and i_p < len(row)) else None)
            hasil.append((nik, pw))
        if hasil:
            return hasil
    return []


class FokusHilang(RuntimeError):
    pass


def cek_stop_dan_pause():
    if stop_event.is_set():
        raise KeyboardInterrupt("Dihentikan oleh pengguna (STOP / ESC).")
    while pause_event.is_set():
        if stop_event.is_set():
            raise KeyboardInterrupt("Dihentikan oleh pengguna (STOP / ESC) selagi dijeda.")
        time.sleep(0.1)


def delay_aman(detik):
    akhir = time.time() + detik
    while True:
        cek_stop_dan_pause()
        sisa = akhir - time.time()
        if sisa <= 0:
            break
        time.sleep(min(0.1, sisa))


def _j(detik):
    """Jeda kecil antar aksi di dalam kolom, dikali pengali 'jeda_kolom' milik mode kecepatan."""
    return max(0.02, detik * CFG['jeda_kolom'])


def kata_kunci():
    return [CFG['window_title']] if CFG['window_title'] else WSA_KEYWORDS


def bukan_gui(judul):
    return bool(judul) and judul.strip() != APP_TITLE


def cocok(judul, kws):
    return bukan_gui(judul) and any(k.lower() in judul.lower() for k in kws if k)


def dapatkan_jendela(kws):
    for title in gw.getAllTitles():
        if not cocok(title, kws):
            continue
        try:
            kandidat = [w for w in gw.getWindowsWithTitle(title) if w.title == title] or gw.getWindowsWithTitle(title)
            if not kandidat:
                continue
            win = kandidat[0]
            if win.isMinimized:
                win.restore()
            try:
                win.activate()
            except Exception:
                try:
                    win.minimize()
                    win.restore()
                except Exception:
                    pass
            delay_aman(0.5)
            return win
        except KeyboardInterrupt:
            raise
        except Exception:
            continue
    return None


def jalankan_dan_deteksi(timeout=30):
    log("Memeriksa apakah aplikasi Storemode sudah terbuka...")
    win = dapatkan_jendela(kata_kunci())
    if win:
        log("Aplikasi sudah terbuka dan terdeteksi.")
        return win
    log("Aplikasi belum terbuka. Membuka otomatis...", 'WARN')
    try:
        subprocess.Popen([CFG['exe_path'], "/launch", CFG['launch_uri']])
    except Exception as e:
        log(f"Gagal meluncurkan aplikasi: {e}", 'ERROR')
        return None
    mulai = time.time()
    while time.time() - mulai < timeout:
        delay_aman(1.0)
        win = dapatkan_jendela(kata_kunci())
        if win:
            log("Aplikasi berhasil diluncurkan dan terdeteksi.")
            return win
    log("Timeout: aplikasi gagal terbuka / jendela tidak ditemukan.", 'ERROR')
    return None


def _aktif_cocok():
    try:
        w = gw.getActiveWindow()
        return w is not None and cocok(w.title, kata_kunci()), w
    except Exception:
        return False, None


def pastikan_wsa_fokus(win):
    """Return jendela WSA yang sudah AKTIF, atau None bila gagal setelah retry."""
    for percobaan in range(1, CFG['max_retry_fokus'] + 1):
        ok, w = _aktif_cocok()
        if ok:
            try:
                return [x for x in gw.getWindowsWithTitle(w.title) if x.title == w.title][0]
            except IndexError:
                return w
        log(f"Jendela target tidak aktif (percobaan {percobaan}/{CFG['max_retry_fokus']}), fokus ulang...", 'WARN')
        baru = dapatkan_jendela(kata_kunci())
        if baru is not None:
            ok, _ = _aktif_cocok()
            if ok:
                return baru
        delay_aman(CFG['delay_retry_fokus'])
    return None


def fokus_wajib(win, konteks):
    w = pastikan_wsa_fokus(win)
    if w is None:
        raise FokusHilang(f"Jendela target hilang fokus ({konteks}).")
    return w


def klik_relatif(win, titik, konteks):
    win = fokus_wajib(win, f"sebelum klik {konteks}")
    rx = min(max(titik[0], 0.0), 1.0)
    ry = min(max(titik[1], 0.0), 1.0)
    x = min(max(int(win.left + win.width * rx), win.left), win.left + win.width - 1)
    y = min(max(int(win.top + win.height * ry), win.top), win.top + win.height - 1)
    pyautogui.moveTo(x, y)
    delay_aman(_j(0.1))
    ok, _ = _aktif_cocok()
    if not ok:
        raise FokusHilang(f"Fokus berpindah tepat sebelum klik {konteks}.")
    pyautogui.click(x, y)
    delay_aman(_j(0.3))
    return win


_RB = {'didukung': None, 'nol': 0, 'paste_gagal': 0, 'paksa_ketik': False}


def reset_status_baca():
    _RB.update({'didukung': None, 'nol': 0, 'paste_gagal': 0, 'paksa_ketik': False})


def _wajib_aktif(konteks="mengetik"):
    ok, _ = _aktif_cocok()
    if not ok:
        raise FokusHilang(f"Fokus jendela target hilang saat {konteks}.")


def _copy_clipboard_aman(teks, maks=5):
    for i in range(1, maks + 1):
        try:
            pyperclip.copy(teks)
        except Exception as e:
            log(f"Gagal copy clipboard ({i}/{maks}): {e}", 'WARN')
            delay_aman(0.25)
            continue
        delay_aman(0.1)
        try:
            if pyperclip.paste() == teks:
                return True
        except Exception:
            pass
        delay_aman(0.25)
    return False


def input_teks(teks, paksa_ketik=False):
    """Mengisi kolom yang SEDANG FOKUS. Fokus jendela dicek sebelum tiap aksi.
    paksa_ketik=True -> selalu ketik karakter demi karakter (tidak bergantung sinkron clipboard)."""
    teks = str(teks)
    _wajib_aktif("menghapus isi kolom")
    pyautogui.hotkey('ctrl', 'a')
    delay_aman(_j(0.1))
    _wajib_aktif("menghapus isi kolom")
    pyautogui.press('backspace')
    delay_aman(_j(0.15))

    pakai_clipboard = CFG['metode_input'] == 'clipboard' and not paksa_ketik and not _RB['paksa_ketik']
    if pakai_clipboard and not _copy_clipboard_aman(teks):
        log(f"Clipboard gagal diverifikasi untuk '{teks}', beralih mengetik langsung.", 'WARN')
        pakai_clipboard = False
    if pakai_clipboard:
        delay_aman(CFG['delay_clipboard'])
        _wajib_aktif("paste")
        pyautogui.hotkey('ctrl', 'v')
    else:
        for ch in teks:
            _wajib_aktif("mengetik")
            pyautogui.write(ch, interval=0, _pause=False)
            delay_aman(CFG['interval_ketik'])
    delay_aman(_j(0.25))


def baca_field(maks_tunggu=None):
    """Baca isi kolom yang sedang fokus: Ctrl+A, Ctrl+C lalu baca clipboard.
    Return teks, atau None bila tidak terbaca / kolom kosong / fitur nonaktif."""
    if not CFG['verifikasi_clipboard'] or _RB['didukung'] is False:
        return None
    try:
        pyperclip.copy('')
    except Exception:
        return None
    _wajib_aktif("membaca isi kolom")
    pyautogui.hotkey('ctrl', 'a')
    delay_aman(_j(0.08))
    pyautogui.hotkey('ctrl', 'c')
    tunggu = maks_tunggu if maks_tunggu is not None else max(CFG['delay_clipboard'], 0.2) + 0.35
    akhir = time.time() + tunggu
    while time.time() < akhir:
        delay_aman(0.05)
        try:
            t = pyperclip.paste()
        except Exception:
            t = ''
        if t:
            return t.strip()
    return None


def _rapat(s):
    return str(s).replace(' ', '').strip()


def kosongkan_field(win, titik, nama):
    """Hapus TOTAL isi kolom sebelum diisi ulang: klik -> Ctrl+A -> Delete -> End -> Backspace berulang.
    Dipakai saat pengisian error supaya teks lama tidak menumpuk dengan teks baru."""
    for _ in range(2):
        win = klik_relatif(win, titik, f"{nama} (hapus)")
        _wajib_aktif("menghapus total isi kolom")
        pyautogui.hotkey('ctrl', 'a')
        delay_aman(_j(0.08))
        pyautogui.press('delete')
        delay_aman(_j(0.08))
        _wajib_aktif("menghapus total isi kolom")
        pyautogui.press('end')
        pyautogui.press('backspace', presses=30, interval=0.01, _pause=False)
        delay_aman(_j(0.1))
        if not CFG['verifikasi_clipboard'] or _RB['didukung'] is not True:
            return win
        if baca_field(0.3) is None:
            return win
        log(f"Kolom {nama} belum bersih setelah dihapus, menghapus lagi...", 'WARN')
    return win


def _catat_paste_gagal():
    """Tempel (Ctrl+V) yang tidak masuk / salah isi biasanya karena sinkron clipboard Windows->Android
    terlambat. Setelah 2x, sesi ini otomatis beralih ke mengetik langsung."""
    _RB['paste_gagal'] += 1
    if _RB['paste_gagal'] >= 2 and CFG['metode_input'] == 'clipboard' and not _RB['paksa_ketik']:
        _RB['paksa_ketik'] = True
        log("Tempel clipboard beberapa kali tidak masuk/salah isi -> beralih mengetik langsung selama sesi ini. "
            "(Naikkan 'Jeda sinkron clipboard' di Pengaturan bila ingin kembali memakai clipboard.)", 'WARN')


def isi_field(win, titik, teks, nama, jangan_berisi=None, bersihkan_dulu=False):
    """(Hapus total bila perlu) -> klik kolom -> (cek fokus tidak nyangkut di kolom lain) -> isi -> baca ulang.
    Setiap pengulangan SELALU menghapus total isi kolom dulu & mengetik langsung (bukan paste).
    Gagal total -> RuntimeError (SKU akan diulang)."""
    teks = str(teks)
    for pct in range(CFG['retry_isi'] + 1):
        if pct > 0 or bersihkan_dulu:
            win = kosongkan_field(win, titik, nama)
        win = klik_relatif(win, titik, nama)

        if jangan_berisi and CFG['verifikasi_clipboard'] and _RB['didukung'] is not False:
            sebelum = baca_field(0.3)
            if sebelum is not None and _rapat(sebelum) == _rapat(jangan_berisi):
                log(f"Fokus masih di kolom lain (isi '{sebelum}') saat akan mengisi {nama}, klik ulang...", 'WARN')
                continue

        input_teks(teks, paksa_ketik=(pct > 0))
        win = fokus_wajib(win, f"setelah mengisi {nama}")

        if not CFG['verifikasi_clipboard'] or _RB['didukung'] is False:
            return win
        hasil = baca_field()
        if hasil is not None:
            _RB['didukung'] = True
            _RB['nol'] = 0
            if _rapat(hasil) == _rapat(teks):
                return win
            log(f"Isi kolom {nama} terbaca '{hasil}', seharusnya '{teks}' (percobaan {pct + 1}), mengisi ulang...", 'WARN')
            if pct == 0:
                _catat_paste_gagal()
            continue

        if _RB['didukung'] is True:
            log(f"Kolom {nama} tampak KOSONG setelah diisi (percobaan {pct + 1}) -- "
                "SKU tidak ditemukan / kolom nonaktif / klik meleset / paste tidak masuk?", 'WARN')
            if pct == 0:
                _catat_paste_gagal()
            continue
        if pct == 0 and CFG['metode_input'] == 'clipboard' and not _RB['paksa_ketik']:
            log(f"Kolom {nama} belum terbaca setelah paste, mencoba mengetik langsung...", 'WARN')
            _catat_paste_gagal()
            continue
        _RB['nol'] += 1
        if _RB['nol'] >= 2:
            _RB['didukung'] = False
            log("Baca ulang isi kolom via clipboard tidak didukung perangkat ini -- dinonaktifkan "
                "untuk sesi ini.", 'WARN')
        return win
    raise RuntimeError(f"Kolom {nama} gagal terisi '{teks}' dengan benar setelah beberapa percobaan.")


_OCR = {'siap': None, 'peringatan': False}
_VERIF = {'warna_tidak_andal': False, 'gagal_warna': 0}


def reset_ocr():
    _OCR.update({'siap': None, 'peringatan': False})


def reset_verif():
    _VERIF.update({'warna_tidak_andal': False, 'gagal_warna': 0})


def ocr_siap():
    """True bila pytesseract + tesseract.exe tersedia (dicek sekali, hasilnya disimpan)."""
    if _OCR['siap'] is not None:
        return _OCR['siap']
    _OCR['siap'] = False
    if pytesseract is None:
        return False
    kandidat = [CFG['tesseract_cmd'].strip(), shutil.which('tesseract') or '',
                r'C:\Program Files\Tesseract-OCR\tesseract.exe',
                r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe']
    for k in kandidat:
        if k and os.path.isfile(k):
            pytesseract.pytesseract.tesseract_cmd = k
            try:
                pytesseract.get_tesseract_version()
                _OCR['siap'] = True
                break
            except Exception:
                continue
    return _OCR['siap']


def baca_teks_ocr(img):
    """Teks lowercase hasil OCR ('' bila kosong), atau None bila OCR tidak tersedia / gagal."""
    if not ocr_siap():
        return None
    try:
        g = img.convert('L')
        if g.width * g.height <= 250000:
            g = g.resize((g.width * 2, g.height * 2))
        return pytesseract.image_to_string(ImageOps.autocontrast(g), lang='eng', config='--psm 6').lower().strip()
    except Exception as e:
        if not _OCR['peringatan']:
            _OCR['peringatan'] = True
            log(f"OCR gagal dijalankan: {e}", 'WARN')
        return None


def _region_abs(win, rel):
    x1, y1, x2, y2 = rel
    l = min(max(int(win.left + win.width * x1), win.left), win.left + win.width - 1)
    t = min(max(int(win.top + win.height * y1), win.top), win.top + win.height - 1)
    r = min(max(int(win.left + win.width * x2), win.left + 1), win.left + win.width)
    b = min(max(int(win.top + win.height * y2), win.top + 1), win.top + win.height)
    return l, t, max(r - l, 1), max(b - t, 1)


def ambil_region(win, rel):
    return pyautogui.screenshot(region=_region_abs(win, rel))


def _titik_sampel_submit():
    x, y = KAL['POS_SUBMIT']
    return (max(0.03, x - 0.30), y)


def _warna(win, titik, r=3):
    """Warna rata-rata area kecil di sekitar titik relatif, atau None bila gagal."""
    try:
        x = min(max(int(win.left + win.width * min(max(titik[0], 0.0), 1.0)), win.left), win.left + win.width - 1)
        y = min(max(int(win.top + win.height * min(max(titik[1], 0.0), 1.0)), win.top), win.top + win.height - 1)
        img = pyautogui.screenshot(region=(max(x - r, 0), max(y - r, 0), 2 * r + 1, 2 * r + 1))
        return tuple(ImageStat.Stat(img.convert('RGB')).mean)
    except Exception:
        return None


def status_warna(c):
    """'aktif' = oranye (Submit siap/ditekan), 'nonaktif' = abu-abu, None = tidak dikenali."""
    if c is None:
        return None
    r, g, b = c
    if r >= 180 and r - b >= 80 and 40 <= g <= r - 20:
        return 'aktif'
    if max(c) - min(c) <= CFG['ambang_abu']:
        return 'nonaktif'
    return None


def _fmt_rgb(c):
    return "tak terbaca" if c is None else f"RGB({c[0]:.0f},{c[1]:.0f},{c[2]:.0f})"


def _alnum(s_):
    return ''.join(c for c in str(s_).lower() if c.isalnum())


def _kata(daftar):
    return [k.strip().lower() for k in str(daftar).split(',') if k.strip()]


def _hitung(teks, kata):
    return sum(teks.count(k) for k in kata)


def _dasar_kata(img, sk, gk):
    """Jumlah kata sukses/gagal yang SUDAH ada pada tangkapan layar sebelum Submit diklik."""
    t = (baca_teks_ocr(img) or '') if img is not None else ''
    return _hitung(t, sk), _hitung(t, gk)


def tunggu_submit_oranye(win):
    """Qty sudah diisi: tombol Submit harus berubah dari abu-abu ke oranye. Kalau tidak -> exception
    SEBELUM klik (aman diulang). Warna yang tak dikenali = tidak bisa dicek, dilanjutkan."""
    batas = time.time() + 3.0
    while True:
        win = fokus_wajib(win, "menunggu tombol Submit aktif")
        w = _warna(win, _titik_sampel_submit())
        if status_warna(w) in ('aktif', None):
            return win
        if time.time() >= batas:
            raise RuntimeError(f"Tombol Submit masih abu-abu ({_fmt_rgb(w)}) -- qty belum diterima / SKU belum termuat.")
        delay_aman(0.2)


def verifikasi_terkirim(win, bukti, t_klik):
    """Dipanggil TEPAT setelah klik Submit. Return (hasil, rinci); hasil = 'sukses' | 'gagal' | 'tidak_pasti'.
    sukses : kata sukses baru muncul di notifikasi, ATAU tombol kembali abu-abu.
    gagal  : kata gagal muncul, ATAU tombol tetap oranye sampai batas waktu (dengan pengaman anti duplikat).
    """
    sk, gk = _kata(CFG['kata_sukses']), _kata(CFG['kata_gagal'])
    batas = t_klik + CFG['timeout_verifikasi']
    dasar = None
    ada_teks = False
    pernah_abu = False
    abu_sejak = None
    warna = None
    while True:
        try:
            win = fokus_wajib(win, "verifikasi Submit")
        except FokusHilang:
            return 'tidak_pasti', "fokus jendela hilang saat verifikasi"
        akhir = time.time() >= batas
        warna = status_warna(_warna(win, _titik_sampel_submit()))
        if warna == 'nonaktif':
            pernah_abu = True
            if abu_sejak is None:
                abu_sejak = time.time()
        try:
            img = ambil_region(win, KAL['REGION_NOTIF'])
        except Exception:
            img = None
        teks = baca_teks_ocr(img) if img is not None else None
        if teks:
            if len(_alnum(teks)) >= 5:
                ada_teks = True
            if any(k in teks for k in sk + gk):
                if dasar is None:
                    dasar = _dasar_kata(bukti.get('notif'), sk, gk)
                if _hitung(teks, gk) > dasar[1]:
                    return 'gagal', "notifikasi gagal terbaca"
                if _hitung(teks, sk) > dasar[0]:
                    _VERIF['gagal_warna'] = 0
                    delay_aman(0.5)
                    if status_warna(_warna(win, _titik_sampel_submit())) == 'aktif' and not _VERIF['warna_tidak_andal']:
                        _VERIF['warna_tidak_andal'] = True
                        log("Tombol Submit tetap oranye walau notifikasi sukses -- warna tidak dipakai lagi sebagai "
                            "tanda gagal pada sesi ini.", 'WARN')
                    return 'sukses', "kata sukses terbaca di notifikasi"
        if akhir or (abu_sejak is not None and time.time() - abu_sejak >= 1.2):
            break
        delay_aman(0.15)

    nama_warna = {'aktif': 'oranye', 'nonaktif': 'abu-abu'}.get(warna, 'tak dikenali')
    rinci = (f"kata sukses tidak terbaca, warna Submit sekarang {nama_warna}, pernah kembali abu-abu: "
             f"{'ya' if pernah_abu else 'tidak'}, OCR {'membaca teks' if ada_teks else 'tidak membaca teks'}")
    if pernah_abu:
        _VERIF['gagal_warna'] = 0
        return 'sukses', rinci
    if warna == 'aktif' and not _VERIF['warna_tidak_andal']:
        if not ada_teks and _VERIF['gagal_warna'] >= 1:
            _VERIF['warna_tidak_andal'] = True
            log("Warna Submit berulang kali tetap oranye tanpa bukti lain -- tidak dipakai lagi sebagai tanda gagal "
                "(cek manual).", 'WARN')
            return 'tidak_pasti', rinci
        _VERIF['gagal_warna'] += 1
        return 'gagal', rinci
    return 'tidak_pasti', rinci


class SubmitBelumMasuk(RuntimeError):
    pass


_STATE = {'kotor': False, 'sudah_klik': False, 'tercatat': True, 'submit_gagal': False, 'ragu': False,
          'nomor': None, 'qty': ''}


def proses_satu_sku(win, sku, qty, ulang=False):
    """Cari SKU -> isi Request Stock -> Submit -> verifikasi hasil. Kegagalan sebelum Submit atau bukti
    Submit belum masuk -> exception (SKU diulang)."""
    _STATE['sudah_klik'] = False
    _STATE['ragu'] = False
    verif = CFG['verifikasi_submit']

    win = fokus_wajib(win, "sebelum cari SKU")
    win = isi_field(win, KAL['POS_CARI_SKU'], sku, "Cari SKU", bersihkan_dulu=ulang)
    _wajib_aktif("menekan Enter")
    pyautogui.press('enter')
    delay_aman(CFG['delay_load_sku'])
    win = fokus_wajib(win, "setelah cari SKU")

    win = isi_field(win, KAL['POS_REQ_STOCK'], qty, "Request Stock", jangan_berisi=sku)
    delay_aman(_j(0.2))

    win = fokus_wajib(win, "sebelum submit")
    bukti = {}
    if verif:
        win = tunggu_submit_oranye(win)
        try:
            bukti['notif'] = ambil_region(win, KAL['REGION_NOTIF'])
        except Exception:
            bukti['notif'] = None
    win = klik_relatif(win, KAL['POS_SUBMIT'], "Submit")
    t_klik = time.time()
    _STATE['sudah_klik'] = True

    if not verif:
        delay_aman(CFG['delay_after_submit'])
        return win
    hasil, rinci = verifikasi_terkirim(win, bukti, t_klik)
    sisa = CFG['delay_after_submit'] - (time.time() - t_klik)
    if sisa > 0:
        delay_aman(sisa)
    if hasil == 'gagal':
        raise SubmitBelumMasuk(f"Submit belum masuk ({rinci}).")
    if hasil == 'tidak_pasti':
        _STATE['ragu'] = True
        log(f"Hasil Submit SKU {sku} tidak bisa dipastikan ({rinci}). Dianggap terkirim -- cek manual.", 'WARN')
    else:
        log(f"Verifikasi Submit SKU {sku}: masuk ({rinci}).")
    return win


def _proses_dengan_retry(win, sku, qty):
    """Return (berhasil, win). Mengulang SKU yang error / belum masuk sampai max_retry_sku kali."""
    maks = CFG['max_retry_sku']
    _STATE['submit_gagal'] = False
    for percobaan in range(1, maks + 1):
        try:
            win = proses_satu_sku(win, sku, qty, ulang=_STATE['kotor'])
            _STATE['kotor'] = False
            _STATE['submit_gagal'] = False
            return True, win
        except pyautogui.FailSafeException:
            raise
        except Exception as e:
            _STATE['kotor'] = True
            _STATE['submit_gagal'] = isinstance(e, SubmitBelumMasuk)
            log(f"Gagal input SKU {sku} (percobaan {percobaan}/{maks}): {e}", 'ERROR')
            if percobaan < maks:
                delay_aman(CFG['delay_retry_sku'])
                w2 = dapatkan_jendela(kata_kunci())
                if w2 is not None:
                    win = w2
    return False, win


PENANDA_HALAMAN = {
    'reqstock': ('new request stock number', 'request stock history', 'cari sku'),
    'home': ('welcome back', 'beranda', 'coba cari', 'furnitur'),
    'profil': ('profil diri', 'statistik penjualan', 'ganti password'),
    'login': ('login sales', 'lupa password', 'sales account'),
}
LANGKAH_NIK = {
    ('keluar', 'reqstock'): ('back', 'home'),
    ('keluar', 'home'): ('profil', 'profil'),
    ('keluar', 'profil'): ('logout', 'login'),
    ('masuk', 'profil'): ('back', 'home'),
    ('masuk', 'home'): ('menu', 'reqstock'),
}
_NIK = {'indeks': 0, 'hitung': 0, 'aktif': '', 'tanggal': ''}


class GantiNikGagal(RuntimeError):
    pass


def _hari_ini():
    return datetime.now().strftime('%Y-%m-%d')


def _samar(nik):
    return '...' + str(nik)[-3:]


def simpan_nik_state():
    if not _pastikan_folder(NIK_FILE):
        return
    try:
        with open(NIK_FILE, 'w', encoding='utf-8') as f:
            json.dump({'indeks': _NIK['indeks'], 'hitung': _NIK['hitung'], 'aktif': _NIK['aktif'],
                       'tanggal': _NIK['tanggal']}, f, indent=2)
    except Exception as e:
        log(f"Gagal menyimpan urutan NIK: {e}", 'WARN')


def muat_nik_state():
    data = {}
    if os.path.exists(NIK_FILE):
        try:
            with open(NIK_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception:
            data = {}
    hari = _hari_ini()
    try:
        _NIK['indeks'] = max(0, int(data.get('indeks', 0) or 0))
        _NIK['hitung'] = max(0, int(data.get('hitung', 0) or 0)) if data.get('tanggal') == hari else 0
    except (TypeError, ValueError):
        _NIK['indeks'], _NIK['hitung'] = 0, 0
    _NIK['aktif'] = str(data.get('aktif', '') or '')
    _NIK['tanggal'] = hari


def reset_nik_state():
    _NIK.update(indeks=0, hitung=0, aktif='', tanggal=_hari_ini())
    simpan_nik_state()


def _nik_cek_tanggal():
    if _NIK['tanggal'] != _hari_ini():
        _NIK['tanggal'] = _hari_ini()
        _NIK['hitung'] = 0


def _nik_catat_sukses():
    _nik_cek_tanggal()
    _NIK['hitung'] += 1
    simpan_nik_state()


def _perlu_ganti_nik():
    return bool(CFG['ganti_nik_aktif']) and CFG['ganti_nik_tiap'] > 0 and _NIK['hitung'] >= CFG['ganti_nik_tiap']


def deteksi_halaman(win):
    """'reqstock' | 'home' | 'profil' | 'login' | '?' (tak dikenali), atau None bila OCR tidak tersedia."""
    try:
        img = ambil_region(win, (0.0, 0.0, 1.0, 1.0))
    except Exception:
        return None
    teks = baca_teks_ocr(img)
    if teks is None:
        return None
    skor = {n: sum(1 for k in ks if k in teks) for n, ks in PENANDA_HALAMAN.items()}
    terbaik = max(skor, key=skor.get)
    return terbaik if skor[terbaik] > 0 else '?'


def _scroll_bawah(win):
    """Gulir halaman Profil ke bawah (roda mouse atau geser)."""
    win = fokus_wajib(win, "menggulir halaman")
    x = int(win.left + win.width * KAL['POS_SCROLL'][0])
    y = int(win.top + win.height * KAL['POS_SCROLL'][1])
    pyautogui.moveTo(x, y)
    delay_aman(_j(0.1))
    for _ in range(max(1, int(CFG['scroll_jumlah']))):
        _wajib_aktif("menggulir halaman")
        if CFG['scroll_metode'] == 'seret':
            y1 = int(win.top + win.height * 0.78)
            y2 = int(win.top + win.height * 0.25)
            pyautogui.moveTo(x, y1)
            pyautogui.dragTo(x, y2, duration=0.35, button='left')
        else:
            pyautogui.scroll(-3)
        delay_aman(0.08)
    delay_aman(0.4)
    return win


def _aksi_nav(win, aksi):
    if aksi == 'back':
        return klik_relatif(win, KAL['POS_BACK'], "panah Back")
    if aksi == 'profil':
        return klik_relatif(win, KAL['POS_PROFIL'], "ikon Profil")
    if aksi == 'logout':
        win = _scroll_bawah(win)
        return klik_relatif(win, KAL['POS_LOGOUT'], "tombol Logout")
    if aksi == 'menu':
        win = klik_relatif(win, KAL['POS_HEADSET'], "ikon Headset")
        delay_aman(CFG['delay_halaman'])
        return klik_relatif(win, KAL['POS_MENU_REQSTOCK'], "menu Request Stock")
    raise GantiNikGagal(f"Aksi navigasi tidak dikenal: {aksi}")


def _tunggu_halaman(win, target):
    """Return (win, hasil): True = halaman target terkonfirmasi, False = tidak muncul sampai batas waktu,
    None = OCR tidak tersedia (tak bisa dikonfirmasi)."""
    delay_aman(CFG['delay_halaman'])
    batas = time.time() + CFG['timeout_halaman']
    while True:
        win = fokus_wajib(win, f"menunggu halaman {target}")
        h = deteksi_halaman(win)
        if h is None:
            return win, None
        if h == target:
            return win, True
        if time.time() >= batas:
            return win, False
        delay_aman(0.4)


def _navigasi(win, mode, target, awal_buta):
    """Pindah halaman sampai 'target'. Dengan OCR: membaca halaman sekarang tiap langkah. Tanpa OCR: mengikuti
    urutan yang diperkirakan mulai dari 'awal_buta'."""
    perkiraan = awal_buta
    tak_dikenal = 0
    gagal_aksi = 0
    for _ in range(14):
        cek_stop_dan_pause()
        win = fokus_wajib(win, "navigasi ganti NIK")
        h = deteksi_halaman(win)
        if h is None:
            h = perkiraan
        if h == target:
            return win
        if h == '?':
            tak_dikenal += 1
            if tak_dikenal >= 4:
                raise GantiNikGagal("Halaman Storemode tidak dikenali (cek apakah aplikasi berada di halaman yang benar "
                                    "dan OCR/Tesseract berfungsi).")
            delay_aman(0.8)
            continue
        langkah = LANGKAH_NIK.get((mode, h))
        if langkah is None:
            raise GantiNikGagal(f"Tidak ada langkah dari halaman '{h}' menuju '{target}'.")
        aksi, tujuan = langkah
        win = _aksi_nav(win, aksi)
        win, ok = _tunggu_halaman(win, tujuan)
        if ok is None:
            perkiraan = tujuan
        elif ok:
            gagal_aksi = 0
        else:
            gagal_aksi += 1
            log(f"Halaman '{tujuan}' belum muncul setelah aksi '{aksi}' (percobaan {gagal_aksi}/3).", 'WARN')
            if gagal_aksi >= 3:
                raise GantiNikGagal(f"Aksi '{aksi}' tidak berhasil memindahkan ke halaman '{tujuan}'. "
                                    "Cek kalibrasi titik klik alur ganti NIK.")
    raise GantiNikGagal("Navigasi ganti NIK terlalu panjang tanpa hasil.")


def _isi_rahasia(win, titik, teks, nama):
    """Isi kolom password: hapus total, ketik karakter demi karakter, TANPA baca ulang/clipboard/log."""
    win = klik_relatif(win, titik, nama)
    _wajib_aktif("mengosongkan password")
    pyautogui.hotkey('ctrl', 'a')
    delay_aman(_j(0.08))
    pyautogui.press('delete')
    delay_aman(_j(0.08))
    pyautogui.press('end')
    pyautogui.press('backspace', presses=40, interval=0.01, _pause=False)
    delay_aman(_j(0.1))
    input_teks(teks, paksa_ketik=True)
    try:
        pyperclip.copy('')
    except Exception:
        pass
    return fokus_wajib(win, f"setelah mengisi {nama}")


def _login(win, nik, pw):
    """Isi NIK + password lalu klik Login Sales. Return (win, berhasil)."""
    if not pw:
        log(f"Password NIK {_samar(nik)} kosong di Excel -- dilewati.", 'WARN')
        return win, False
    win = isi_field(win, KAL['POS_LOGIN_NIK'], nik, "NIK login", bersihkan_dulu=True)
    win = _isi_rahasia(win, KAL['POS_LOGIN_PASS'], pw, "password login")
    win = klik_relatif(win, KAL['POS_LOGIN_BTN'], "Login Sales")
    delay_aman(CFG['delay_halaman'])
    batas = time.time() + CFG['timeout_halaman'] + 4
    while True:
        win = fokus_wajib(win, "menunggu hasil login")
        h = deteksi_halaman(win)
        if h is None:
            delay_aman(2.0)
            return win, True
        if h in ('home', 'profil', 'reqstock'):
            return win, True
        if time.time() >= batas:
            return win, False
        delay_aman(0.5)


def _nik_berikut(daftar):
    n = len(daftar)
    if _NIK['indeks'] >= n:
        if CFG['nik_ulang']:
            _NIK['indeks'] = 0
        else:
            raise GantiNikGagal(f"NIK habis: semua {n} NIK di Excel sudah dipakai. Tambah NIK di Excel atau aktifkan "
                                "'Ulangi dari NIK pertama'. Progres tersimpan, bisa dilanjutkan.")
    i = _NIK['indeks']
    _NIK['indeks'] += 1
    return i, daftar[i]


def ganti_nik(win, daftar):
    """Logout lalu login dengan NIK berikutnya dari Excel, kembali ke menu Request Stock. Return win."""
    pertama = True
    for _ in range(len(daftar) + 1):
        i, (nik, pw) = _nik_berikut(daftar)
        log(f"Ganti login ke NIK ke-{i + 1} dari {len(daftar)} ({_samar(nik)})...")
        win = _navigasi(win, 'keluar', 'login', 'reqstock' if pertama else 'login')
        pertama = False
        win, ok = _login(win, nik, pw)
        if not ok:
            log(f"Login NIK ke-{i + 1} ({_samar(nik)}) gagal / ditolak. Mencoba NIK berikutnya.", 'WARN')
            simpan_nik_state()
            continue
        win = _navigasi(win, 'masuk', 'reqstock', 'profil')
        _nik_cek_tanggal()
        _NIK.update(hitung=0, aktif=_samar(nik))
        simpan_nik_state()
        RUN['nik'] = f"NIK aktif: ke-{i + 1}/{len(daftar)} ({_samar(nik)})"
        _STATE['kotor'] = False
        log(f"Login NIK ke-{i + 1} ({_samar(nik)}) berhasil, kembali ke menu Request Stock.")
        tg_kirim(f"\U0001F511 Ganti NIK: sekarang NIK ke-{i + 1} dari {len(daftar)} ({_samar(nik)}).")
        return win
    raise GantiNikGagal("Semua NIK gagal login. Cek NIK/password di Excel dan kalibrasi alur login.")


def tes_ganti_nik_sekarang(daftar):
    """Dijalankan di thread terpisah dari tombol 'Tes Ganti NIK Sekarang'."""
    try:
        win = dapatkan_jendela(kata_kunci())
        if not win:
            log("Jendela Storemode tidak ditemukan untuk tes ganti NIK.", 'ERROR')
            return
        reset_status_baca()
        ganti_nik(win, daftar)
        log("Tes ganti NIK selesai.")
    except GantiNikGagal as e:
        log(f"Tes ganti NIK gagal: {e}", 'ERROR')
    except KeyboardInterrupt as e:
        log(f"Tes ganti NIK dihentikan: {e}", 'WARN')
    except Exception as e:
        log(f"Tes ganti NIK error: {e}", 'ERROR')
    finally:
        Q.put(('selesai', []))


def jalankan_automasi(indeks_mulai=0):
    gagal = []
    permanen = []
    RUN.update(status='berjalan', total=0, nomor=indeks_mulai, sku='-', sukses=0, proses=0, ronde=0,
               gagal=[], permanen=[], ragu=[], mulai=time.time(), akhir=None, alasan='',
               mode=PRESET_INFO[CFG['mode_kecepatan']][0])
    _STATE.update(sudah_klik=False, tercatat=True, nomor=None, qty='', ragu=False, submit_gagal=False, kotor=False)
    daftar_nik = []
    try:
        data = muat_data_excel()
        if not data:
            RUN['alasan'] = 'File Excel tidak berisi data SKU yang valid.'
            log(RUN['alasan'], 'ERROR')
            return
        total = len(data)
        indeks_mulai = max(0, min(indeks_mulai, total))
        RUN.update(total=total, nomor=indeks_mulai)
        Q.put(('progress', (indeks_mulai, total)))
        if indeks_mulai:
            log(f"Melanjutkan dari SKU ke-{indeks_mulai + 1} (melewati {indeks_mulai} SKU).")
        log(f"Total SKU: {total} | Mode: {PRESET_INFO[CFG['mode_kecepatan']][0]} | "
            f"Input: {CFG['metode_input']} | Percobaan/SKU: {CFG['max_retry_sku']} | "
            f"Verifikasi Submit: {'ON' if CFG['verifikasi_submit'] else 'OFF'}")
        if CFG['verifikasi_submit'] and not ocr_siap():
            log("OCR tidak tersedia (pytesseract / Tesseract belum terpasang) -- verifikasi hanya memakai "
                "warna tombol Submit (abu-abu/oranye).", 'WARN')

        reset_status_baca()
        reset_verif()
        if CFG['ganti_nik_aktif']:
            _nik_cek_tanggal()
            daftar_nik = muat_data_nik()
            if not daftar_nik:
                RUN['alasan'] = (f"Ganti NIK aktif, tapi kolom '{CFG['kolom_nik']}' tidak ditemukan / kosong di Excel.")
                log(RUN['alasan'] + " Program dihentikan.", 'ERROR')
                return
            log(f"Ganti NIK otomatis AKTIF: tiap {CFG['ganti_nik_tiap']} SKU | {len(daftar_nik)} NIK di Excel | "
                f"NIK berikutnya: ke-{_NIK['indeks'] + 1} | SKU pada login saat ini: {_NIK['hitung']}")
        win = jalankan_dan_deteksi()
        if not win:
            RUN['alasan'] = 'Gagal mendeteksi/membuka aplikasi target.'
            log(RUN['alasan'] + " Program dihentikan.", 'ERROR')
            return

        tg_kirim(f"\u25B6\uFE0F Automasi dimulai\nTotal: {total} SKU"
                 + (f" (lanjut dari ke-{indeks_mulai + 1})" if indeks_mulai else "")
                 + f"\nMode: {RUN['mode']}")
        log(f"Mulai dalam {CFG['delay_countdown']:g} detik...")
        delay_aman(CFG['delay_countdown'])
        log("Memulai penginputan data otomatis...")

        for idx in range(indeks_mulai, total):
            cek_stop_dan_pause()
            if daftar_nik and _perlu_ganti_nik():
                win = ganti_nik(win, daftar_nik)
            sku, qty = data[idx]
            nomor = idx + 1
            RUN['sku'] = sku
            _STATE.update(nomor=nomor, qty=qty, tercatat=False, sudah_klik=False)
            Q.put(('sku', sku))
            log(f"[{nomor}/{total}] Memproses SKU: {sku} | Request Stock: {qty}")
            ok, win = _proses_dengan_retry(win, sku, qty)
            RUN['nomor'] = nomor
            RUN['proses'] += 1
            if ok:
                RUN['sukses'] += 1
                _nik_catat_sukses()
                status = 'SUKSES'
                if _STATE['ragu']:
                    RUN['ragu'].append(sku)
                    status = 'SUKSES (cek manual)'
                log(f"Submit SKU {sku} terkirim.")
                simpan_history(sku, qty, status)
                Q.put(('history', (sku, qty, status)))
            elif _STATE['submit_gagal']:
                permanen.append(sku)
                RUN['permanen'] = list(permanen)
                log(f"SKU {sku} BELUM terinput setelah {CFG['max_retry_sku']}x percobaan submit -- cek manual.", 'ERROR')
                simpan_history(sku, qty, 'GAGAL PERMANEN')
                Q.put(('history', (sku, qty, 'GAGAL PERMANEN')))
                tg_kirim(f"\u274C SKU {sku} belum terinput setelah {CFG['max_retry_sku']}x percobaan submit (cek manual).\n"
                         f"Progres {nomor}/{total}")
            else:
                RUN['gagal'].append(sku)
                log(f"SKU {sku} gagal {CFG['max_retry_sku']}x -- masuk antrian ronde ulang.", 'WARN')
                gagal.append((nomor, sku, qty))
                simpan_history(sku, qty, 'GAGAL')
                Q.put(('history', (sku, qty, 'GAGAL')))
                if CFG['telegram_notif_gagal']:
                    tg_kirim(f"\u26A0\uFE0F SKU {sku} gagal {CFG['max_retry_sku']}x (masuk ronde ulang).\n"
                             f"Progres {nomor}/{total}")
            _STATE['tercatat'] = True
            simpan_progres(nomor, total, sku)
            Q.put(('progress', (nomor, total)))
            iv = int(CFG['telegram_interval'])
            if iv > 0 and RUN['proses'] % iv == 0 and nomor < total:
                tg_kirim(teks_status())

        for ronde in range(1, CFG['ronde_ulang'] + 1):
            if not gagal:
                break
            RUN['ronde'] = ronde
            log(f"RONDE ULANG {ronde}/{CFG['ronde_ulang']}: mengulang {len(gagal)} SKU yang gagal...", 'WARN')
            tg_kirim(f"\U0001F501 Ronde ulang {ronde}/{CFG['ronde_ulang']}: mengulang {len(gagal)} SKU yang gagal")
            delay_aman(2.0)
            sisa = []
            for n, (nomor, sku, qty) in enumerate(gagal, 1):
                cek_stop_dan_pause()
                if daftar_nik and _perlu_ganti_nik():
                    win = ganti_nik(win, daftar_nik)
                RUN['sku'] = sku
                _STATE.update(nomor=None, qty=qty, tercatat=False, sudah_klik=False)
                Q.put(('sku', sku))
                log(f"[Ulang {n}/{len(gagal)}] SKU: {sku} | Request Stock: {qty}")
                ok, win = _proses_dengan_retry(win, sku, qty)
                if ok:
                    RUN['sukses'] += 1
                    _nik_catat_sukses()
                    if sku in RUN['gagal']:
                        RUN['gagal'].remove(sku)
                    status = 'SUKSES (ulang)'
                    if _STATE['ragu']:
                        RUN['ragu'].append(sku)
                        status = 'SUKSES (ulang, cek manual)'
                    log(f"Submit SKU {sku} terkirim (ulang).")
                    simpan_history(sku, qty, status)
                    Q.put(('history', (sku, qty, status)))
                elif _STATE['submit_gagal']:
                    if sku in RUN['gagal']:
                        RUN['gagal'].remove(sku)
                    permanen.append(sku)
                    RUN['permanen'] = list(permanen)
                    log(f"SKU {sku} BELUM terinput setelah {CFG['max_retry_sku']}x percobaan submit -- cek manual.", 'ERROR')
                    simpan_history(sku, qty, 'GAGAL PERMANEN')
                    Q.put(('history', (sku, qty, 'GAGAL PERMANEN')))
                else:
                    sisa.append((nomor, sku, qty))
                _STATE['tercatat'] = True
            gagal = sisa

        hapus_progres()
        RUN['permanen'] = permanen + [s_ for _, s_, _ in gagal]
        RUN['gagal'] = []
        RUN['status'] = 'selesai'
        if gagal:
            for _n, sku, qty in gagal:
                simpan_history(sku, qty, 'GAGAL PERMANEN')
                Q.put(('history', (sku, qty, 'GAGAL PERMANEN')))
        if RUN['permanen']:
            log(f"SELESAI DENGAN {len(RUN['permanen'])} SKU GAGAL PERMANEN: {', '.join(RUN['permanen'][:20])}", 'WARN')
        else:
            log("SUKSES: semua data SKU berhasil diinput!")
        if RUN['ragu']:
            log(f"{len(RUN['ragu'])} SKU hasilnya tidak bisa dipastikan -- cek manual di Storemode: "
                f"{', '.join(RUN['ragu'][:20])}", 'WARN')

    except FileNotFoundError:
        RUN.update(status='error', alasan=f"File Excel tidak ditemukan: {CFG['excel_file']}")
        log(f"File '{CFG['excel_file']}' tidak ditemukan.", 'ERROR')
    except KeyError as e:
        RUN.update(status='error', alasan=f"Kolom header {e} tidak ditemukan di Excel.")
        log(f"Kolom header {e} tidak ditemukan di Excel. Cek nama kolom di menu Pengaturan.", 'ERROR')
    except pyautogui.FailSafeException:
        RUN.update(status='dihentikan', alasan='FailSafe: kursor di pojok kiri-atas layar.')
        log("PROSES DIHENTIKAN PAKSA (FailSafe: kursor di pojok layar).", 'WARN')
    except KeyboardInterrupt as e:
        if _STATE['sudah_klik'] and not _STATE['tercatat']:
            sku_t, qty_t = RUN['sku'], _STATE['qty']
            RUN['sukses'] += 1
            RUN['ragu'].append(sku_t)
            simpan_history(sku_t, qty_t, 'SUKSES (cek manual)')
            Q.put(('history', (sku_t, qty_t, 'SUKSES (cek manual)')))
            if _STATE['nomor'] is not None:
                simpan_progres(_STATE['nomor'], RUN['total'], sku_t)
            log(f"SKU {sku_t} sudah di-submit tapi belum sempat diverifikasi -- cek manual di Storemode.", 'WARN')
        RUN.update(status='dihentikan', alasan=str(e))
        log(f"PROSES DIHENTIKAN: {e}", 'WARN')
    except GantiNikGagal as e:
        RUN.update(status='error', alasan=f"Ganti NIK gagal: {e}")
        log(f"Ganti NIK gagal: {e}", 'ERROR')
    except Exception as e:
        RUN.update(status='error', alasan=str(e))
        log(f"Kesalahan tidak terduga: {e}", 'ERROR')
    finally:
        if RUN['status'] == 'berjalan':
            RUN['status'] = 'error'
        RUN['akhir'] = time.time()
        Q.put(('selesai', permanen + [s_ for _, s_, _ in gagal]))
        tg_kirim(teks_laporan(akhir=True))


TG_API = "https://api.telegram.org"
_tg = {'stop': None, 'sender': None, 'chat_terakhir': '', 'asing': set()}
_tg_out = queue.Queue()
_tg_lock = threading.Lock()
TG_KEYBOARD = {'keyboard': [['/status', '/laporan'], ['/mulai', '/lanjutkan'], ['/jeda', '/lanjut', '/berhenti']],
               'resize_keyboard': True}

TG_BANTUAN = (
    "\U0001F916 Automasi Panel\n\n"
    "/status - progres terkini\n"
    "/laporan - laporan lengkap (terinput & gagal)\n"
    "/mulai - mulai dari SKU nomor 1\n"
    "/lanjutkan - lanjut dari progres tersimpan\n"
    "/jeda - jeda sementara\n"
    "/lanjut - lanjutkan setelah dijeda\n"
    "/berhenti - hentikan proses\n"
    "/id - tampilkan Chat ID")

PANDUAN_TELEGRAM = (
    "CARA MENGHUBUNGKAN TELEGRAM\n\n"
    "1. Buka Telegram, cari @BotFather lalu kirim /newbot.\n"
    "   Ikuti petunjuknya (beri nama & username yang berakhiran 'bot').\n"
    "   BotFather akan memberi BOT TOKEN, bentuknya: 123456789:AAxxxxxxxxxxxxxxxxxxxxxxxx\n\n"
    "2. Buka bot baru Anda di Telegram (klik link dari BotFather), tekan START / kirim pesan apa saja.\n\n"
    "3. Di aplikasi ini: menu Pengaturan > kartu Telegram.\n"
    "   - Tempel Bot Token.\n"
    "   - Klik 'Ambil Chat ID' (otomatis terisi dari pesan yang tadi Anda kirim).\n"
    "     Alternatif: kirim /id ke bot saat Telegram sudah Aktif, Chat ID dibalas oleh bot.\n"
    "   - Nyalakan saklar 'Aktifkan Telegram' lalu klik 'Simpan Pengaturan'.\n\n"
    "4. Klik 'Tes Kirim'. Pesan uji harus masuk ke Telegram Anda.\n\n"
    "5. Selesai. Kirim /help ke bot untuk daftar perintah.\n\n"
    "BERBAGI BOT KE REKAN (TAMU)\n"
    "1. Beri rekan link bot Anda (t.me/username_bot). Rekan membuka bot lalu kirim /start atau pesan apa saja.\n"
    "2. Bot membalas Chat ID rekan itu, dan Anda (admin) dikabari lewat Telegram.\n"
    "3. Di aplikasi ini: Pengaturan > Telegram > Chat ID Tamu. Klik 'Ambil ID Terakhir...' (atau ketik manual),\n"
    "   klik 'Tambah', lalu 'Simpan Pengaturan'.\n"
    "4. Tamu bisa melihat laporan/progres dan memakai /mulai /jeda /lanjut /berhenti.\n"
    "   Daftar tamu hanya bisa diubah dari aplikasi ini (admin).\n"
    "5. Hapus tamu: pilih Chat ID di daftar > 'Hapus Terpilih' > Simpan Pengaturan.\n\n"
    "CATATAN\n"
    "- Hanya Chat ID admin dan tamu yang tersimpan yang bisa mengendalikan program. Chat lain diabaikan.\n"
    "- Komputer harus menyala, program terbuka, dan terhubung internet.\n"
    "- Token tersimpan sebagai teks di file pengaturan (D:\\macro). Jangan dibagikan; kalau bocor,\n"
    "  buat token baru lewat @BotFather (/revoke).")


def _tg_bersih(teks, token=None):
    t = str(teks)
    for tok in {(token or '').strip(), CFG.get('telegram_token', '').strip()}:
        if tok:
            t = t.replace(tok, '***')
    return t


def tg_siap():
    return bool(CFG['telegram_aktif'] and CFG['telegram_token'].strip())


def tg_id_valid(v):
    v = str(v).strip()
    if v.startswith('-'):
        v = v[1:]
    return v.isdigit()


def tg_admin_id():
    return str(CFG.get('telegram_chat_id', '')).strip()


def tg_daftar_tamu():
    """Daftar Chat ID tamu (unik, valid, bukan admin)."""
    admin = tg_admin_id()
    hasil = []
    mentah = str(CFG.get('telegram_chat_tambahan', '')).replace(';', ',').replace('\n', ',')
    for p in mentah.split(','):
        p = p.strip()
        if p and tg_id_valid(p) and p != admin and p not in hasil:
            hasil.append(p)
    return hasil


def tg_semua_id():
    """Admin + tamu: semua chat yang boleh menerima pesan & mengontrol."""
    admin = tg_admin_id()
    return ([admin] if admin else []) + tg_daftar_tamu()


def _tg_api(metode, data=None, timeout=15, token=None):
    tok = (token if token is not None else CFG['telegram_token']).strip()
    req = urllib.request.Request(f"{TG_API}/bot{tok}/{metode}", data=json.dumps(data or {}).encode('utf-8'),
                                 headers={'Content-Type': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode('utf-8'))
    except urllib.error.HTTPError as e:
        try:
            return json.loads(e.read().decode('utf-8'))
        except Exception:
            return {'ok': False, 'description': f"HTTP {e.code}", 'error_code': e.code}


def _fmt_durasi(detik):
    d = int(max(0, detik))
    h, r = divmod(d, 3600)
    m, s = divmod(r, 60)
    return f"{h}j {m}m {s}d" if h else (f"{m}m {s}d" if m else f"{s}d")


def _label_status():
    st = RUN['status']
    if st == 'berjalan':
        return "\u23F8 Dijeda" if pause_event.is_set() else "\u25B6\uFE0F Berjalan"
    return {'siap': "\U0001F4A4 Siap (belum berjalan)", 'selesai': "\u2705 Selesai", 'dihentikan': "\u23F9 Dihentikan",
            'error': "\u274C Berhenti karena error"}.get(st, st)


def teks_status():
    total, nomor = RUN['total'], RUN['nomor']
    if RUN['status'] == 'siap' and not total:
        return "\U0001F4A4 Belum ada proses berjalan.\nKetik /mulai untuk memulai."
    persen = (nomor / total * 100) if total else 0
    baris = [f"\U0001F4CA Status: {_label_status()}", f"Progres: {nomor}/{total} ({persen:.0f}%)"]
    if RUN['status'] == 'berjalan':
        baris.append(f"SKU saat ini: {RUN['sku']}")
    baris += [f"\u2705 Terinput: {RUN['sukses']}",
              f"\u26A0\uFE0F Gagal (menunggu ulang): {len(RUN['gagal'])}",
              f"\u274C Gagal permanen: {len(RUN['permanen'])}"]
    if RUN['ragu']:
        baris.append(f"\U0001F50E Perlu dicek manual: {len(RUN['ragu'])}")
    if RUN['nik']:
        baris.append(f"\U0001F511 {RUN['nik']} | SKU pada login ini: {_NIK['hitung']}/{CFG['ganti_nik_tiap']}")
    if RUN['mulai']:
        lama = (RUN['akhir'] or time.time()) - RUN['mulai']
        baris.append(f"\u23F1 Lama: {_fmt_durasi(lama)}")
        if RUN['status'] == 'berjalan' and RUN['proses'] > 0 and total > nomor:
            baris.append(f"\u23F3 Perkiraan sisa: {_fmt_durasi(lama / RUN['proses'] * (total - nomor))}")
    return "\n".join(baris)


def teks_laporan(akhir=False):
    total, nomor = RUN['total'], RUN['nomor']
    judul = "\U0001F4CB LAPORAN AKHIR" if akhir else "\U0001F4CB LAPORAN"
    baris = [judul, f"Status: {_label_status()}"]
    if RUN['alasan'] and RUN['status'] in ('error', 'dihentikan'):
        baris.append(f"Keterangan: {RUN['alasan']}")
    baris += [f"Diproses: {nomor}/{total}",
              f"\u2705 Berhasil terinput: {RUN['sukses']}",
              f"\u274C Gagal permanen: {len(RUN['permanen'])}"]
    if RUN['permanen']:
        baris.append("   " + ", ".join(RUN['permanen'][:30]) + (" ..." if len(RUN['permanen']) > 30 else ""))
    if RUN['ragu']:
        baris.append(f"\U0001F50E Hasil tidak bisa dipastikan (cek manual): {len(RUN['ragu'])}")
        baris.append("   " + ", ".join(RUN['ragu'][:30]) + (" ..." if len(RUN['ragu']) > 30 else ""))
    if RUN['gagal']:
        baris.append(f"\u26A0\uFE0F Gagal, belum diulang: {len(RUN['gagal'])}")
        baris.append("   " + ", ".join(RUN['gagal'][:30]) + (" ..." if len(RUN['gagal']) > 30 else ""))
    if total and nomor < total and RUN['status'] != 'berjalan':
        baris.append(f"Belum diproses: {total - nomor}  (ketik /lanjutkan untuk meneruskan)")
    if RUN['mulai']:
        baris.append(f"\u23F1 Lama: {_fmt_durasi((RUN['akhir'] or time.time()) - RUN['mulai'])}")
    return "\n".join(baris)


def _tg_sender_loop():
    while True:
        teks, chat_id, kb = _tg_out.get()
        if not tg_siap():
            continue
        cid = chat_id or tg_admin_id()
        if not cid:
            continue
        payload = {'chat_id': cid, 'text': teks[:4000]}
        if kb:
            payload['reply_markup'] = TG_KEYBOARD
        terkirim = False
        for _ in range(3):
            try:
                res = _tg_api('sendMessage', payload, timeout=15)
                if res.get('ok'):
                    terkirim = True
                    break
                tunggu = (res.get('parameters') or {}).get('retry_after')
                if tunggu:
                    time.sleep(min(int(tunggu), 30))
                    continue
                log(f"Telegram menolak pesan ke {cid}: {_tg_bersih(res.get('description', '?'))}", 'WARN')
                terkirim = True
                break
            except Exception as e:
                log(f"Telegram gagal kirim: {_tg_bersih(e)}", 'WARN')
                time.sleep(2)
        if not terkirim:
            log("Pesan Telegram dilewati (koneksi bermasalah).", 'WARN')


def tg_kirim(teks, chat_id=None, kb=False):
    """Antrikan pesan (tidak pernah memblokir proses automasi).
    Tanpa chat_id -> dikirim ke admin DAN semua tamu."""
    if not tg_siap():
        return
    target = [str(chat_id)] if chat_id else tg_semua_id()
    if not target:
        return
    with _tg_lock:
        if _tg['sender'] is None:
            _tg['sender'] = threading.Thread(target=_tg_sender_loop, daemon=True)
            _tg['sender'].start()
    for cid in target:
        _tg_out.put((str(teks), cid, kb))


def _tg_tangani(upd):
    msg = upd.get('message') or {}
    teks = (msg.get('text') or '').strip()
    chat = str((msg.get('chat') or {}).get('id', ''))
    if not teks or not chat:
        return
    cmd = teks.split()[0].split('@')[0].lower()
    admin = tg_admin_id()
    izin_admin = bool(admin) and chat == admin
    izin = chat in tg_semua_id()
    pengirim = msg.get('from') or {}
    nama = str(pengirim.get('first_name') or pengirim.get('username') or chat)[:30]

    if not izin:
        _tg['chat_terakhir'] = chat
        log(f"Telegram: pesan dari chat yang belum terdaftar diabaikan (Chat ID: {chat}).", 'WARN')
        if admin:
            tg_kirim(f"\u26D4 Chat ini belum diizinkan.\nChat ID Anda: {chat}\n"
                     "Kirim angka itu ke admin agar ditambahkan sebagai tamu.", chat_id=chat)
            if chat not in _tg['asing']:
                _tg['asing'].add(chat)
                tg_kirim(f"\U0001F514 {nama} (Chat ID: {chat}) mencoba memakai bot ini tapi belum terdaftar.\n"
                         "Untuk mengizinkan: Pengaturan > Telegram > Chat ID Tamu > Tambah, lalu Simpan Pengaturan.",
                         chat_id=admin)
        else:
            tg_kirim(f"\u26D4 Chat ini belum diizinkan.\nChat ID Anda: {chat}\n"
                     "Masukkan angka itu di Pengaturan > Telegram > Chat ID, lalu Simpan.", chat_id=chat)
        return

    if _tg['chat_terakhir'] == chat:
        _tg['chat_terakhir'] = ''
    peran = 'ADMIN' if izin_admin else 'TAMU'
    siapa = nama if izin_admin else f"{nama} (tamu)"

    def balas(t):
        tg_kirim(t, chat_id=chat, kb=True)

    def kabari(t):
        for cid in tg_semua_id():
            if cid != chat:
                tg_kirim(t, chat_id=cid)

    if cmd not in ('/id', '/start', '/help', '/bantuan', '/status', '/progres', '/laporan'):
        log(f"Telegram: perintah {cmd} dari {siapa} (Chat ID {chat}).")

    berjalan = RUN['status'] == 'berjalan'
    if cmd == '/id':
        balas(f"Chat ID Anda: {chat}\nPeran: {peran}\nChat ini sudah terhubung \u2705")
    elif cmd in ('/start', '/help', '/bantuan'):
        balas(TG_BANTUAN + f"\n\nPeran Anda: {peran}")
    elif cmd in ('/status', '/progres'):
        balas(teks_status())
    elif cmd == '/laporan':
        balas(teks_laporan())
    elif cmd in ('/mulai', '/lanjutkan'):
        if berjalan:
            balas("\u26A0\uFE0F Automasi sedang berjalan. Ketik /status untuk melihat progres.")
        else:
            balas("\u25B6\uFE0F Perintah diterima, memulai automasi...")
            kabari(f"\U0001F464 {siapa} memulai automasi dari Telegram.")
            Q.put(('tg_mulai', 'lanjut' if cmd == '/lanjutkan' else 'awal'))
    elif cmd == '/jeda':
        if berjalan and not pause_event.is_set():
            pause_event.set()
            Q.put(('jeda', True))
            balas("\u23F8 Automasi dijeda. Ketik /lanjut untuk meneruskan.")
            kabari(f"\U0001F464 {siapa} menjeda automasi.")
        else:
            balas("Tidak ada proses yang bisa dijeda (belum berjalan / sudah dijeda).")
    elif cmd == '/lanjut':
        if berjalan and pause_event.is_set():
            pause_event.clear()
            Q.put(('jeda', False))
            balas("\u25B6\uFE0F Automasi dilanjutkan.")
            kabari(f"\U0001F464 {siapa} melanjutkan automasi.")
        else:
            balas("Tidak ada proses yang sedang dijeda.")
    elif cmd in ('/berhenti', '/stop'):
        if berjalan:
            pause_event.clear()
            stop_event.set()
            Q.put(('hk_stop', None))
            balas("\u23F9 Menghentikan automasi... laporan akhir akan dikirim.")
            kabari(f"\U0001F464 {siapa} menghentikan automasi.")
        else:
            balas("Tidak ada proses yang sedang berjalan.")
    else:
        balas("Perintah tidak dikenal. Ketik /help untuk daftar perintah.")


def _tg_poll_loop(stop):
    offset = None
    siap = False
    sudah_409 = False
    while not stop.is_set():
        try:
            if not siap:
                info = _tg_api('getMe', timeout=15)
                if not info.get('ok'):
                    Q.put(('tg_status', ('ERROR', f"Token ditolak Telegram: {_tg_bersih(info.get('description', '?'))}")))
                    return
                nama = (info.get('result') or {}).get('username', '?')
                Q.put(('tg_status', ('OK', f"Terhubung sebagai @{nama}")))
                lama = _tg_api('getUpdates', {'offset': -1, 'timeout': 0}, timeout=15)
                if lama.get('ok') and lama.get('result'):
                    offset = lama['result'][-1]['update_id'] + 1
                siap = True
                continue
            data = {'timeout': 15, 'allowed_updates': ['message']}
            if offset is not None:
                data['offset'] = offset
            res = _tg_api('getUpdates', data, timeout=25)
            if stop.is_set():
                break
            if not res.get('ok'):
                kode = res.get('error_code')
                if kode == 409:
                    if not sudah_409:
                        sudah_409 = True
                        log("Telegram: ada program lain yang memakai bot ini (konflik 409). Pastikan hanya satu "
                            "Automasi Panel yang aktif per bot.", 'WARN')
                elif kode == 401:
                    Q.put(('tg_status', ('ERROR', "Token tidak valid / sudah dicabut.")))
                    return
                stop.wait(5)
                continue
            sudah_409 = False
            for upd in res.get('result', []):
                offset = upd['update_id'] + 1
                try:
                    _tg_tangani(upd)
                except Exception as e:
                    log(f"Telegram: gagal memproses perintah: {_tg_bersih(e)}", 'WARN')
        except Exception as e:
            if stop.is_set():
                break
            Q.put(('tg_status', ('ERROR', f"Koneksi Telegram bermasalah, mencoba lagi... ({_tg_bersih(e)[:80]})")))
            siap = False if offset is None else siap
            stop.wait(5)


def tg_hentikan():
    with _tg_lock:
        if _tg['stop'] is not None:
            _tg['stop'].set()
            _tg['stop'] = None


def tg_terapkan():
    """Jalankan/hentikan penerima perintah sesuai pengaturan saat ini."""
    tg_hentikan()
    if tg_siap():
        stop = threading.Event()
        with _tg_lock:
            _tg['stop'] = stop
        threading.Thread(target=_tg_poll_loop, args=(stop,), daemon=True).start()
    else:
        Q.put(('tg_status', ('OFF', "Telegram nonaktif")))


def tg_ambil_chat_id(token):
    """Cari Chat ID dari pesan terakhir yang dikirim ke bot (jalan di thread terpisah)."""
    def kerja():
        try:
            if _tg['chat_terakhir']:
                Q.put(('tg_chatid', ('OK', _tg['chat_terakhir'])))
                return
            tg_hentikan()
            time.sleep(0.5)
            res = _tg_api('getUpdates', {'timeout': 0}, timeout=15, token=token)
            if not res.get('ok'):
                Q.put(('tg_chatid', ('GAGAL', f"Telegram: {_tg_bersih(res.get('description', '?'), token)}")))
                return
            chat = ''
            for upd in res.get('result', []):
                c = ((upd.get('message') or {}).get('chat') or {}).get('id')
                if c is not None:
                    chat = str(c)
            if chat:
                Q.put(('tg_chatid', ('OK', chat)))
            else:
                Q.put(('tg_chatid', ('GAGAL', "Belum ada pesan masuk ke bot. Buka bot di Telegram, tekan START / "
                                              "kirim pesan apa saja, lalu klik tombol ini lagi.")))
        except Exception as e:
            Q.put(('tg_chatid', ('GAGAL', f"Gagal menghubungi Telegram: {_tg_bersih(e, token)}")))
        finally:
            Q.put(('tg_restart', None))
    threading.Thread(target=kerja, daemon=True).start()


def tg_tes(token, chat_id):
    """Kirim pesan uji memakai isian di layar (belum perlu disimpan)."""
    def kerja():
        try:
            res = _tg_api('sendMessage', {'chat_id': chat_id,
                                          'text': "\u2705 Tes dari Automasi Panel berhasil.\nKetik /help untuk daftar perintah.",
                                          'reply_markup': TG_KEYBOARD}, timeout=15, token=token)
            if res.get('ok'):
                Q.put(('tg_hasil', (True, "Pesan uji terkirim. Cek Telegram Anda.")))
            else:
                Q.put(('tg_hasil', (False, f"Telegram menolak: {_tg_bersih(res.get('description', '?'), token)}")))
        except Exception as e:
            Q.put(('tg_hasil', (False, f"Gagal menghubungi Telegram: {_tg_bersih(e, token)}")))
    threading.Thread(target=kerja, daemon=True).start()


C_TOPBAR = '#161616'
C_SIDEBAR = '#232323'
C_BG = '#262626'
C_CARD = '#303030'
C_LOG = '#1c1d1d'
C_ENTRY = '#343638'
C_NAV_ON = '#3f3f3f'
C_NAV_HOVER = '#333333'
C_TEKS = '#f2f2f2'
C_MUTED = '#a9a9a9'
C_BIRU = '#3b82f6'
C_HIJAU = '#2ecc71'
C_ORANYE = '#f39c12'
C_MERAH = '#e74c3c'
C_ABU = '#5b6470'

F_N = ("Segoe UI", 10)
F_B = ("Segoe UI", 10, "bold")
F_S = ("Segoe UI", 9)
F_T = ("Segoe UI", 16)
F_V = ("Segoe UI", 13, "bold")
F_MONO = ("Consolas", 9)

STATUS_MAP = {
    'siap': ('Siap', C_BIRU), 'berjalan': ('Berjalan', C_HIJAU), 'dijeda': ('Dijeda', C_ORANYE),
    'berhenti': ('Menghentikan...', C_MERAH), 'selesai': ('Selesai', C_HIJAU),
    'gagal': ('Selesai (ada gagal)', C_MERAH),
}
LOG_WARNA = {'INFO': '#d9d9d9', 'WARN': '#f5b041', 'ERROR': '#ff6b6b'}

DAFTAR_KALIBRASI = [
    ('POS_CARI_SKU', 'Klik: Kolom Cari SKU', 'titik'),
    ('POS_REQ_STOCK', 'Klik: Kolom Request Stock', 'titik'),
    ('POS_SUBMIT', 'Klik: Tombol Submit', 'titik'),
    ('REGION_NOTIF', "Area: notifikasi 'success' (OCR)", 'area'),
]

FIELD_PENGATURAN = [
    ('kolom_sku', 'Nama kolom SKU', str),
    ('kolom_req', 'Nama kolom Request Stock', str),
    ('default_qty', 'Quantity default (jika Excel kosong)', str),
    ('launch_uri', 'URI peluncur aplikasi', str),
    ('delay_countdown', 'delay_countdown: hitung mundur mulai (dtk)', float),
    ('delay_load_sku', 'delay_load_sku: tunggu setelah cari SKU (dtk)', float),
    ('delay_after_submit', 'delay_after_submit: tunggu setelah Submit (dtk)', float),
    ('max_retry_fokus', 'max_retry_fokus: percobaan fokus ulang', int),
    ('delay_retry_fokus', 'delay_retry_fokus: jeda antar fokus ulang (dtk)', float),
    ('max_retry_sku', 'max_retry_sku: percobaan per SKU', int),
    ('delay_retry_sku', 'delay_retry_sku: jeda sebelum ulang SKU (dtk)', float),
    ('ronde_ulang', 'Ronde ulang SKU yang tetap gagal', int),
    ('retry_isi', 'Isi ulang per kolom (maks.)', int),
    ('interval_ketik', 'Jeda antar karakter saat mengetik (dtk)', float),
    ('delay_clipboard', 'Jeda sinkron clipboard (dtk)', float),
    ('jeda_kolom', 'Jeda antar aksi di kolom (pengali, 1 = normal)', float),
    ('timeout_verifikasi', 'Batas tunggu verifikasi Submit (dtk)', float),
    ('ambang_abu', 'Batas selisih RGB warna abu-abu (1-255)', float),
    ('kata_sukses', 'Kata notifikasi sukses (pisah koma)', str),
    ('kata_gagal', 'Kata notifikasi gagal (pisah koma)', str),
    ('tesseract_cmd', 'Path tesseract.exe (untuk OCR)', str),
]
MIN_NILAI = {'max_retry_fokus': 1, 'max_retry_sku': 1, 'timeout_verifikasi': 1, 'ambang_abu': 1, 'timeout_halaman': 1,
             'scroll_jumlah': 1}
MAKS_NILAI = {'ambang_abu': 255}

FIELD_NIK = [
    ('ganti_nik_tiap', 'Ganti NIK tiap berapa SKU terinput', int),
    ('kolom_nik', 'Nama kolom NIK di Excel', str),
    ('kolom_password', 'Nama kolom Password di Excel', str),
    ('sheet_nik', 'Nama sheet NIK (kosong = otomatis)', str),
    ('delay_halaman', 'Tunggu minimum tiap pindah halaman (dtk)', float),
    ('timeout_halaman', 'Batas tunggu halaman muncul (dtk, butuh OCR)', float),
    ('scroll_jumlah', 'Jumlah gulir ke bawah di halaman Profil', int),
]
SEMUA_FIELD = FIELD_PENGATURAN + FIELD_NIK

DAFTAR_KALIBRASI_NIK = [
    ('POS_BACK', 'Klik: panah Back (kiri atas halaman)', 'titik'),
    ('POS_PROFIL', 'Klik: ikon orang / Profil (kanan atas)', 'titik'),
    ('POS_SCROLL', 'Titik gulir di halaman Profil', 'titik'),
    ('POS_LOGOUT', 'Klik: tombol Logout (paling bawah)', 'titik'),
    ('POS_LOGIN_NIK', 'Klik: kolom NIK (halaman login)', 'titik'),
    ('POS_LOGIN_PASS', 'Klik: kolom Password (login)', 'titik'),
    ('POS_LOGIN_BTN', 'Klik: tombol Login Sales', 'titik'),
    ('POS_HEADSET', 'Klik: ikon Headset (halaman Beranda)', 'titik'),
    ('POS_MENU_REQSTOCK', 'Klik: menu Request Stock (setelah Headset)', 'titik'),
]
SEMUA_KAL = DAFTAR_KALIBRASI + DAFTAR_KALIBRASI_NIK


def tbtn(master, text, cmd, warna=C_ABU, font=F_B, state='normal', padx=10, pady=5, width=None):
    opsi = {'width': width} if width else {}
    return tk.Button(master, text=text, command=cmd, bg=warna, fg='white', activebackground=warna,
                     activeforeground='white', disabledforeground='#9aa0a6', font=font, relief='flat', bd=0,
                     cursor='hand2', padx=padx, pady=pady, state=state, **opsi)


def tentry(master, show=None):
    return tk.Entry(master, bg=C_ENTRY, fg='#dce4ee', insertbackground='#dce4ee', relief='flat', bd=0,
                    highlightthickness=1, highlightbackground='#565b5e', highlightcolor=C_BIRU, font=F_N,
                    show=show or '')


def kartu(master, judul=None):
    f = tk.Frame(master, bg=C_CARD)
    if judul:
        tk.Label(f, text=judul, bg=C_CARD, fg=C_TEKS, font=F_B, anchor='w').pack(fill='x', padx=12, pady=(8, 4))
    return f


def ringkas(path, n=40):
    if not path:
        return "(belum dipilih)"
    return path if len(path) <= n else "..." + path[-(n - 3):]


class ScrollFrame(tk.Frame):
    """Bingkai bergulir ringan (satu Canvas). Isi diletakkan di .isi"""

    def __init__(self, master, bg):
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
        self.isi = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.isi, anchor='nw')
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        self.isi.bind('<Configure>', lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>', lambda e: self.canvas.itemconfigure(self._win, width=e.width))


class App(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x540")
        self.minsize(600, 420)
        self.configure(bg=C_BG)

        self.thread = None
        self.thread_buka = None
        self.sidebar_tampil = True
        self.win_target = None
        self.nilai_baru = {}
        self.hal = {}
        self.nav = {}
        self.scroll = {}
        self.halaman_aktif = None
        self._semua = []
        self._wrap = []
        self._wrap_terakhir = 0

        self._gaya()
        self._bangun_topbar()
        body = tk.Frame(self, bg=C_BG)
        body.pack(fill='both', expand=True)
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self._bangun_sidebar(body)
        self.konten = tk.Frame(body, bg=C_BG)
        self.konten.grid(row=0, column=1, sticky='nsew')
        self.konten.bind('<Configure>', self._atur_wrap)
        self.bind_all('<MouseWheel>', self._roda)

        self._bangun_kontrol()
        self._bangun_pengaturan()
        self._bangun_kalibrasi()
        self._bangun_riwayat()
        self._muat_history_awal()
        self.tampilkan('kontrol')

        self._daftar_hotkey()
        tg_terapkan()
        self.protocol("WM_DELETE_WINDOW", self._tutup)
        self.after(200, self._pompa_antrian)
        log(f"Hotkey global aktif -> [{STOP_KEY.upper()}] = Stop, [{PAUSE_KEY.upper()}] = Jeda/Lanjut "
            "(berfungsi kapan saja, walau GUI sedang tidak fokus).")

    def _gaya(self):
        st = ttk.Style(self)
        try:
            st.theme_use('clam')
        except tk.TclError:
            pass
        st.configure('Treeview', background=C_LOG, fieldbackground=C_LOG, foreground=C_TEKS, rowheight=22,
                     borderwidth=0, font=F_S)
        st.configure('Treeview.Heading', background='#3a3a3a', foreground=C_TEKS, font=F_B, borderwidth=0)
        st.map('Treeview', background=[('selected', '#2a5db0')])
        st.map('Treeview.Heading', background=[('active', '#454545')])
        st.configure('Dark.Horizontal.TProgressbar', troughcolor='#4a4f55', background='#2a7fd4',
                     borderwidth=0, thickness=10)
        st.configure('Vertical.TScrollbar', background='#4a4f55', troughcolor=C_BG, bordercolor=C_BG,
                     arrowcolor=C_TEKS, relief='flat')
        st.map('Vertical.TScrollbar', background=[('active', '#5d636b')])
        st.configure('TCombobox', fieldbackground=C_ENTRY, background='#4a4f55', foreground='#dce4ee',
                     arrowcolor=C_TEKS, bordercolor='#565b5e')
        st.map('TCombobox', fieldbackground=[('readonly', C_ENTRY)], foreground=[('readonly', '#dce4ee')],
               selectbackground=[('readonly', C_ENTRY)], selectforeground=[('readonly', '#dce4ee')])
        self.option_add('*TCombobox*Listbox.background', C_ENTRY)
        self.option_add('*TCombobox*Listbox.foreground', '#dce4ee')
        self.option_add('*TCombobox*Listbox.selectBackground', '#2a5db0')

    def _label_wrap(self, parent, text, fg=C_MUTED, font=F_S):
        lbl = tk.Label(parent, text=text, bg=parent.cget('bg'), fg=fg, font=font, anchor='w', justify='left',
                       wraplength=420)
        self._wrap.append(lbl)
        return lbl

    def _atur_wrap(self, event):
        lebar = max(240, event.width - 90)
        if abs(lebar - self._wrap_terakhir) < 12:
            return
        self._wrap_terakhir = lebar
        for lbl in self._wrap:
            lbl.configure(wraplength=lebar)

    def _roda(self, event):
        sf = self.scroll.get(self.halaman_aktif)
        if sf is not None:
            langkah = int(-event.delta / 120) or (-1 if event.delta > 0 else 1)
            sf.canvas.yview_scroll(langkah, 'units')

    @staticmethod
    def _btn(b, state=None, text=None, warna=None):
        kw = {}
        if state:
            kw['state'] = state
        if text:
            kw['text'] = text
        if warna:
            kw.update(bg=warna, activebackground=warna)
        b.configure(**kw)

    def _bangun_topbar(self):
        bar = tk.Frame(self, bg=C_TOPBAR, height=40)
        bar.pack(fill='x')
        bar.pack_propagate(False)
        tk.Button(bar, text="\u2630", command=self._toggle_sidebar, bg=C_TOPBAR, fg=C_TEKS,
                  activebackground=C_NAV_HOVER, activeforeground=C_TEKS, relief='flat', bd=0,
                  font=("Segoe UI", 14, "bold"), cursor='hand2', padx=10).pack(side='left', padx=(6, 2))
        tk.Label(bar, text="\u2699  " + APP_TITLE, bg=C_TOPBAR, fg=C_TEKS, font=F_B).pack(side='left', padx=6)

    def _bangun_sidebar(self, body):
        self.sidebar = tk.Frame(body, bg=C_SIDEBAR, width=150)
        self.sidebar.grid(row=0, column=0, sticky='ns')
        self.sidebar.pack_propagate(False)
        menu = [('kontrol', '\u2302  Kontrol'), ('pengaturan', '\u2699  Pengaturan'),
                ('kalibrasi', '\u25CE  Kalibrasi'), ('riwayat', '\u25A4  Riwayat')]
        for kunci, teks in menu:
            b = tk.Button(self.sidebar, text=teks, anchor='w', bg=C_SIDEBAR, fg=C_TEKS,
                          activebackground=C_NAV_HOVER, activeforeground=C_TEKS, relief='flat', bd=0,
                          font=F_N, cursor='hand2', padx=10, pady=8, command=lambda k=kunci: self.tampilkan(k))
            b.pack(fill='x', padx=8, pady=(12 if kunci == 'kontrol' else 3, 0))
            self.nav[kunci] = b
        self.lbl_side_status = tk.Label(self.sidebar, text="\u25CF Siap", bg=C_SIDEBAR, fg=C_HIJAU, font=F_S)
        self.lbl_side_status.pack(side='bottom', pady=10)

    def _toggle_sidebar(self):
        if self.sidebar_tampil:
            self.sidebar.grid_remove()
        else:
            self.sidebar.grid()
        self.sidebar_tampil = not self.sidebar_tampil

    def tampilkan(self, kunci):
        if self.halaman_aktif:
            self.hal[self.halaman_aktif].pack_forget()
        self.hal[kunci].pack(fill='both', expand=True, padx=14, pady=(10, 8))
        self.halaman_aktif = kunci
        for k, b in self.nav.items():
            b.configure(bg=C_NAV_ON if k == kunci else C_SIDEBAR)
        if kunci == 'kalibrasi':
            self._refresh_jendela()

    def _halaman(self, kunci, judul, bisa_gulir=False):
        f = tk.Frame(self.konten, bg=C_BG)
        self.hal[kunci] = f
        tk.Label(f, text=judul, bg=C_BG, fg=C_TEKS, font=F_T, anchor='w').pack(fill='x', pady=(0, 8))
        if not bisa_gulir:
            return f
        sf = ScrollFrame(f, C_BG)
        sf.pack(fill='both', expand=True)
        self.scroll[kunci] = sf
        return sf.isi

    def _bangun_kontrol(self):
        f = self._halaman('kontrol', "Kontrol Otomasi")
        baris = tk.Frame(f, bg=C_BG)
        baris.pack(fill='x')
        for i in range(3):
            baris.grid_columnconfigure(i, weight=1, uniform='k')
        self.val = {}
        for i, (kunci, judul, awal) in enumerate([('status', 'STATUS', 'Siap'), ('progress', 'PROGRESS', '-'),
                                                  ('sku', 'SKU SAAT INI', '-')]):
            k = tk.Frame(baris, bg=C_CARD)
            k.grid(row=0, column=i, sticky='ew', padx=(0 if i == 0 else 4, 0 if i == 2 else 4))
            tk.Label(k, text=judul, bg=C_CARD, fg=C_MUTED, font=F_S, anchor='w').pack(fill='x', padx=10, pady=(8, 0))
            v = tk.Label(k, text=awal, bg=C_CARD, fg=C_BIRU if kunci == 'status' else C_TEKS, font=F_V, anchor='w')
            v.pack(fill='x', padx=10, pady=(0, 8))
            self.val[kunci] = v

        self.bar = ttk.Progressbar(f, style='Dark.Horizontal.TProgressbar', maximum=100, mode='determinate')
        self.bar.pack(fill='x', pady=(10, 10))

        tb = tk.Frame(f, bg=C_BG)
        tb.pack(fill='x')
        for i in range(3):
            tb.grid_columnconfigure(i, weight=1, uniform='b')
        self.b_mulai = tbtn(tb, "\u25B6  Mulai", self.mulai, C_HIJAU, font=("Segoe UI", 11, "bold"), pady=9)
        self.b_mulai.grid(row=0, column=0, sticky='ew', padx=(0, 4))
        self.b_jeda = tbtn(tb, "\u23F8  Jeda", self.toggle_jeda, C_ORANYE, font=("Segoe UI", 11, "bold"),
                           state='disabled', pady=9)
        self.b_jeda.grid(row=0, column=1, sticky='ew', padx=4)
        self.b_stop = tbtn(tb, "\u25A0  Berhenti", self.berhenti, C_MERAH, font=("Segoe UI", 11, "bold"),
                           state='disabled', pady=9)
        self.b_stop.grid(row=0, column=2, sticky='ew', padx=(4, 0))

        self._label_wrap(f, f"Hotkey global: [{STOP_KEY.upper()}] = Berhenti, [{PAUSE_KEY.upper()}] = "
                            "Jeda/Lanjutkan, tetap berfungsi walau jendela ini tidak fokus. "
                            "Darurat: arahkan kursor ke pojok kiri-atas layar.").pack(fill='x', pady=(8, 4))
        tk.Label(f, text="Log Aktivitas", bg=C_BG, fg=C_TEKS, font=F_B, anchor='w').pack(fill='x', pady=(2, 4))
        fr = tk.Frame(f, bg=C_LOG)
        fr.pack(fill='both', expand=True)
        self.log_box = tk.Text(fr, bg=C_LOG, fg='#d9d9d9', font=F_MONO, wrap='word', relief='flat', bd=0,
                               height=6, state='disabled', padx=8, pady=6)
        sb = ttk.Scrollbar(fr, orient='vertical', command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=sb.set)
        self.log_box.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        for lv, w in LOG_WARNA.items():
            self.log_box.tag_configure(lv, foreground=w)

    def _tulis_log(self, level, teks):
        ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.log_box.configure(state='normal')
        self.log_box.insert('end', f"{ts} [{level}] {teks}\n", level)
        if int(self.log_box.index('end-1c').split('.')[0]) > MAKS_BARIS_LOG:
            self.log_box.delete('1.0', '51.0')
        self.log_box.see('end')
        self.log_box.configure(state='disabled')

    def _set_status(self, kunci):
        teks, warna = STATUS_MAP[kunci]
        self.val['status'].configure(text=teks, fg=warna)
        self.lbl_side_status.configure(text=f"\u25CF {teks}", fg=warna)

    def _set_progress(self, sudah, total):
        persen = (sudah / total * 100) if total else 0
        self.bar['value'] = persen
        self.val['progress'].configure(text=f"{sudah}/{total} ({persen:.0f}%)" if total else "-")

    def _baris_entry(self, parent, label, show=None):
        r = tk.Frame(parent, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=2)
        r.grid_columnconfigure(0, minsize=250)
        r.grid_columnconfigure(1, weight=1)
        tk.Label(r, text=label, bg=C_CARD, fg=C_TEKS, font=F_S, anchor='w', justify='left',
                 wraplength=245).grid(row=0, column=0, sticky='w')
        e = tentry(r, show=show)
        e.grid(row=0, column=1, sticky='ew', padx=(6, 0), ipady=3)
        return e

    @staticmethod
    def _saklar(parent, teks, var, command=None):
        return tk.Checkbutton(parent, text=teks, variable=var, command=command, bg=C_CARD, fg=C_TEKS,
                              activebackground=C_CARD, activeforeground=C_TEKS, selectcolor='#3b4048',
                              font=F_S, bd=0, highlightthickness=0, anchor='w')

    def _bangun_pengaturan(self):
        sc = self._halaman('pengaturan', "Pengaturan", bisa_gulir=True)

        k1 = kartu(sc, "Data & Aplikasi")
        k1.pack(fill='x', pady=(0, 8))
        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=3)
        tk.Label(r, text="File Excel", width=13, anchor='w', bg=C_CARD, fg=C_TEKS, font=F_S).pack(side='left')
        self.var_excel = tk.StringVar(value=ringkas(CFG['excel_file']))
        tk.Label(r, textvariable=self.var_excel, anchor='w', bg=C_CARD, fg=C_MUTED, font=F_MONO).pack(
            side='left', fill='x', expand=True)
        tbtn(r, "Pratinjau", self.pratinjau, C_BIRU, font=F_S, pady=2).pack(side='right')
        tbtn(r, "Pilih...", self.pilih_excel, C_ABU, font=F_S, pady=2).pack(side='right', padx=5)

        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=3)
        tk.Label(r, text="Aplikasi (.exe)", width=13, anchor='w', bg=C_CARD, fg=C_TEKS, font=F_S).pack(side='left')
        self.var_exe = tk.StringVar(value=ringkas(CFG['exe_path']))
        tk.Label(r, textvariable=self.var_exe, anchor='w', bg=C_CARD, fg=C_MUTED, font=F_MONO).pack(
            side='left', fill='x', expand=True)
        tbtn(r, "Pilih...", self.pilih_exe, C_ABU, font=F_S, pady=2).pack(side='right')
        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(3, 10))
        self.b_buka = tbtn(r, "Buka Aplikasi", self.buka_aplikasi, C_ABU, font=F_S, pady=3)
        self.b_buka.pack(side='left')

        k2 = kartu(sc, "Mode Kecepatan")
        k2.pack(fill='x', pady=(0, 8))
        r = tk.Frame(k2, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=2)
        self.var_mode = tk.StringVar(value=CFG['mode_kecepatan'])
        for kunci in ('aman', 'seimbang', 'cepat'):
            tk.Radiobutton(r, text=PRESET_INFO[kunci][0], variable=self.var_mode, value=kunci,
                           command=self._ubah_mode, bg=C_CARD, fg=C_TEKS, activebackground=C_CARD,
                           activeforeground=C_TEKS, selectcolor='#3b4048', font=F_N, bd=0,
                           highlightthickness=0).pack(side='left', padx=(0, 14))
        self.lbl_mode = self._label_wrap(k2, "")
        self.lbl_mode.pack(fill='x', padx=12, pady=(2, 8))

        k3 = kartu(sc, "Pengisian, Delay & Pengulangan")
        k3.pack(fill='x', pady=(0, 8))
        self.ent = {}
        for key, label, _tipe in FIELD_PENGATURAN:
            self.ent[key] = self._baris_entry(k3, label)
        r = tk.Frame(k3, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(4, 2))
        r.grid_columnconfigure(0, minsize=250)
        r.grid_columnconfigure(1, weight=1)
        tk.Label(r, text="Metode input teks", bg=C_CARD, fg=C_TEKS, font=F_S, anchor='w').grid(row=0, column=0, sticky='w')
        self.var_metode = tk.StringVar(value=CFG['metode_input'])
        cb = ttk.Combobox(r, values=['ketik_langsung', 'clipboard'], textvariable=self.var_metode, state='readonly')
        cb.grid(row=0, column=1, sticky='ew', padx=(6, 0))
        cb.bind('<MouseWheel>', lambda e: 'break')
        self.var_verif = tk.BooleanVar(value=CFG['verifikasi_clipboard'])
        self._saklar(k3, "Baca ulang isi kolom lewat clipboard setelah diisi", self.var_verif).pack(
            anchor='w', padx=12, pady=(6, 0))
        self.var_vsub = tk.BooleanVar(value=CFG['verifikasi_submit'])
        self._saklar(k3, "Verifikasi hasil Submit (kata 'success' + warna tombol), ulangi bila belum masuk", self.var_vsub).pack(
            anchor='w', padx=12, pady=(2, 8))

        k5 = kartu(sc, "Ganti NIK Otomatis")
        k5.pack(fill='x', pady=(0, 8))
        self.var_nik_aktif = tk.BooleanVar(value=CFG['ganti_nik_aktif'])
        self._saklar(k5, "Aktifkan ganti NIK otomatis (logout, lalu login NIK berikutnya dari Excel)",
                     self.var_nik_aktif).pack(anchor='w', padx=12, pady=(0, 4))
        for key, label, _t in FIELD_NIK:
            self.ent[key] = self._baris_entry(k5, label)
        r = tk.Frame(k5, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(4, 2))
        r.grid_columnconfigure(0, minsize=250)
        r.grid_columnconfigure(1, weight=1)
        tk.Label(r, text="Cara gulir ke bawah di halaman Profil", bg=C_CARD, fg=C_TEKS, font=F_S,
                 anchor='w').grid(row=0, column=0, sticky='w')
        self.var_scroll = tk.StringVar(value=CFG['scroll_metode'])
        cb2 = ttk.Combobox(r, values=['roda', 'seret'], textvariable=self.var_scroll, state='readonly')
        cb2.grid(row=0, column=1, sticky='ew', padx=(6, 0))
        cb2.bind('<MouseWheel>', lambda e: 'break')
        self.ent_nikstate = {
            'hitung': self._baris_entry(k5, "SKU sudah diinput pada login saat ini"),
            'nik_berikut': self._baris_entry(k5, "NIK berikutnya yang dipakai (nomor urut di Excel)"),
        }
        self.var_nik_ulang = tk.BooleanVar(value=CFG['nik_ulang'])
        self._saklar(k5, "Ulangi dari NIK pertama bila NIK habis", self.var_nik_ulang).pack(
            anchor='w', padx=12, pady=(4, 0))
        self._label_wrap(k5, "Excel: kolom NIK dan Password (boleh di sheet yang sama dengan SKU atau di sheet lain). "
                             "Password hanya dibaca saat login dan tidak pernah ditulis ke log, riwayat, atau Telegram. "
                             "Titik klik alur ini dikalibrasi di menu Kalibrasi (kartu 3).").pack(
            fill='x', padx=12, pady=(4, 2))
        r = tk.Frame(k5, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(6, 10))
        tbtn(r, "Pratinjau NIK", self.pratinjau_nik, C_BIRU, font=F_S, pady=3).pack(side='left')
        tbtn(r, "Reset Urutan NIK", self.reset_urutan_nik, C_ABU, font=F_S, pady=3).pack(side='left', padx=5)
        tbtn(r, "Tes Ganti NIK Sekarang", self.tes_ganti_nik, C_ORANYE, font=F_S, pady=3).pack(side='left')

        k4 = kartu(sc, "Telegram (laporan & kendali jarak jauh)")
        k4.pack(fill='x', pady=(0, 8))
        self.lbl_tg = self._label_wrap(k4, "Status: nonaktif")
        self.lbl_tg.pack(fill='x', padx=12, pady=(0, 4))
        self.ent_tg = {
            'telegram_token': self._baris_entry(k4, "Bot Token (dari @BotFather)", show='\u2022'),
            'telegram_chat_id': self._baris_entry(k4, "Chat ID ADMIN (Anda)"),
            'telegram_interval': self._baris_entry(k4, "Ringkasan otomatis tiap N SKU (0 = mati)"),
        }
        self.var_tg_aktif = tk.BooleanVar(value=CFG['telegram_aktif'])
        self._saklar(k4, "Aktifkan Telegram", self.var_tg_aktif).pack(anchor='w', padx=12, pady=(6, 0))
        self.var_tg_gagal = tk.BooleanVar(value=CFG['telegram_notif_gagal'])
        self._saklar(k4, "Kabari tiap ada SKU gagal", self.var_tg_gagal).pack(anchor='w', padx=12, pady=(2, 0))
        r = tk.Frame(k4, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(8, 10))
        tbtn(r, "Ambil Chat ID", self.tg_ambil_id, C_ABU, font=F_S, pady=3).pack(side='left')
        tbtn(r, "Tes Kirim", self.tg_tes_kirim, C_BIRU, font=F_S, pady=3).pack(side='left', padx=5)
        tbtn(r, "Cara Menghubungkan", self.tg_panduan, C_ABU, font=F_S, pady=3).pack(side='left')

        tk.Label(k4, text="Chat ID Tamu (rekan yang boleh melihat laporan & ikut mengontrol)", bg=C_CARD,
                 fg=C_TEKS, font=F_B, anchor='w').pack(fill='x', padx=12, pady=(6, 2))
        self._label_wrap(k4, "Chat ID di atas = ADMIN (hanya Anda). Daftar tamu hanya bisa diubah dari sini. "
                             "Tamu bisa melihat semua pesan dan memakai /mulai /jeda /lanjut /berhenti. "
                             "Klik 'Simpan Pengaturan' agar perubahan berlaku.").pack(fill='x', padx=12, pady=(0, 4))
        fl = tk.Frame(k4, bg=C_CARD)
        fl.pack(fill='x', padx=12, pady=2)
        self.lst_tamu = tk.Listbox(fl, height=4, bg=C_ENTRY, fg='#dce4ee', selectbackground='#2a5db0',
                                   selectforeground='white', relief='flat', bd=0, highlightthickness=1,
                                   highlightbackground='#565b5e', font=F_MONO, exportselection=False,
                                   activestyle='none')
        sbt = ttk.Scrollbar(fl, orient='vertical', command=self.lst_tamu.yview)
        self.lst_tamu.configure(yscrollcommand=sbt.set)
        self.lst_tamu.pack(side='left', fill='x', expand=True)
        sbt.pack(side='right', fill='y')
        self.lst_tamu.bind('<MouseWheel>', lambda e: 'break')
        r = tk.Frame(k4, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(4, 2))
        self.ent_tamu = tentry(r)
        self.ent_tamu.pack(side='left', fill='x', expand=True, ipady=3)
        tbtn(r, "Tambah", self.tg_tamu_tambah, C_HIJAU, font=F_S, pady=3).pack(side='left', padx=(6, 0))
        tbtn(r, "Hapus Terpilih", self.tg_tamu_hapus, C_MERAH, font=F_S, pady=3).pack(side='left', padx=(5, 0))
        r = tk.Frame(k4, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=(2, 10))
        tbtn(r, "Ambil ID Terakhir yang Menghubungi Bot", self.tg_tamu_ambil, C_ABU, font=F_S, pady=3).pack(
            side='left')
        self._isi_form()

        bt = tk.Frame(sc, bg=C_BG)
        bt.pack(fill='x', pady=(2, 8))
        tbtn(bt, "\u2713 Simpan Pengaturan", self.simpan_form, C_HIJAU, pady=7).pack(side='left')
        tbtn(bt, "Reset ke Default", self.reset_form, C_ABU, pady=7).pack(side='left', padx=8)

    def _isi_form(self):
        for key, _l, _t in SEMUA_FIELD:
            self.ent[key].delete(0, 'end')
            self.ent[key].insert(0, f"{CFG[key]:g}" if isinstance(CFG[key], float) else str(CFG[key]))
        self.var_metode.set(CFG['metode_input'])
        self.var_verif.set(bool(CFG['verifikasi_clipboard']))
        self.var_vsub.set(bool(CFG['verifikasi_submit']))
        self.var_excel.set(ringkas(CFG['excel_file']))
        self.var_exe.set(ringkas(CFG['exe_path']))
        self.var_mode.set(CFG['mode_kecepatan'])
        self._deskripsi_mode(CFG['mode_kecepatan'])
        for key, e in self.ent_tg.items():
            e.delete(0, 'end')
            e.insert(0, str(CFG[key]))
        self.var_tg_aktif.set(bool(CFG['telegram_aktif']))
        self.var_tg_gagal.set(bool(CFG['telegram_notif_gagal']))
        self.lst_tamu.delete(0, 'end')
        for cid_tamu in tg_daftar_tamu():
            self.lst_tamu.insert('end', cid_tamu)
        self.var_nik_aktif.set(bool(CFG['ganti_nik_aktif']))
        self.var_nik_ulang.set(bool(CFG['nik_ulang']))
        self.var_scroll.set(CFG['scroll_metode'])
        self._segarkan_state_nik()

    def _deskripsi_mode(self, mode):
        label, est, desk = PRESET_INFO[mode]
        self.lbl_mode.configure(text=f"{label} ({est}). {desk}")

    def _jalan(self):
        return self.thread is not None and self.thread.is_alive()

    def _blok_jika_jalan(self):
        if self._jalan():
            messagebox.showwarning("Sedang Berjalan", "Hentikan proses automasi dulu sebelum mengubah ini.")
            return True
        return False

    def simpan_form(self):
        if self._blok_jika_jalan():
            return
        baru = {}
        for key, label, tipe in SEMUA_FIELD:
            raw = self.ent[key].get().strip()
            try:
                baru[key] = tipe(raw) if tipe is not str else raw
            except ValueError:
                messagebox.showerror("Pengaturan", f"Nilai '{raw}' pada \"{label}\" tidak valid.")
                return
            if tipe is not str:
                minimum = MIN_NILAI.get(key, 0)
                if baru[key] < minimum or baru[key] > MAKS_NILAI.get(key, float('inf')):
                    messagebox.showerror("Pengaturan", f"\"{label}\" harus antara {minimum} dan "
                                         f"{MAKS_NILAI.get(key, 'tak terbatas')}.")
                    return
        try:
            nik_hitung = int(self.ent_nikstate['hitung'].get().strip() or 0)
            nik_nomor = int(self.ent_nikstate['nik_berikut'].get().strip() or 1)
            if nik_hitung < 0 or nik_nomor < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("Pengaturan", "\"SKU sudah diinput\" harus 0 atau lebih, dan \"NIK berikutnya\" "
                                               "harus nomor urut 1 atau lebih.")
            return
        if self.var_nik_aktif.get() and (not baru['kolom_nik'] or not baru['kolom_password'] or baru['ganti_nik_tiap'] < 1):
            messagebox.showerror("Pengaturan", "Ganti NIK aktif: isi nama kolom NIK, kolom Password, dan jumlah SKU "
                                               "per NIK (minimal 1).")
            return
        if not baru['kolom_sku'] or not baru['kolom_req']:
            messagebox.showerror("Pengaturan", "Nama kolom SKU & Request Stock tidak boleh kosong.")
            return
        tok = self.ent_tg['telegram_token'].get().strip()
        cid = self.ent_tg['telegram_chat_id'].get().strip()
        try:
            interval = int(self.ent_tg['telegram_interval'].get().strip() or 0)
            if interval < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Pengaturan", "\"Ringkasan otomatis tiap N SKU\" harus angka 0 atau lebih.")
            return
        if tok and ':' not in tok:
            messagebox.showerror("Pengaturan", "Bot Token tidak valid. Bentuknya: 123456789:AAxxxxxxxx (dari @BotFather).")
            return
        if cid and not tg_id_valid(cid):
            messagebox.showerror("Pengaturan", "Chat ID harus berupa angka (boleh diawali tanda minus).")
            return
        if self.var_tg_aktif.get() and not tok:
            messagebox.showerror("Pengaturan", "Isi Bot Token dulu sebelum mengaktifkan Telegram.")
            return
        tamu = []
        for x in self.lst_tamu.get(0, 'end'):
            x = str(x).strip()
            if x and tg_id_valid(x) and x != cid and x not in tamu:
                tamu.append(x)
        if tamu and not cid:
            messagebox.showerror("Pengaturan", "Isi Chat ID admin (Chat ID Anda) dulu sebelum memakai Chat ID Tamu.")
            return
        CFG.update(baru)
        CFG['metode_input'] = self.var_metode.get()
        CFG['verifikasi_clipboard'] = bool(self.var_verif.get())
        CFG['verifikasi_submit'] = bool(self.var_vsub.get())
        CFG.update(ganti_nik_aktif=bool(self.var_nik_aktif.get()), nik_ulang=bool(self.var_nik_ulang.get()),
                   scroll_metode=self.var_scroll.get())
        _NIK['hitung'] = nik_hitung
        _NIK['indeks'] = nik_nomor - 1
        simpan_nik_state()
        reset_ocr()
        CFG.update(telegram_token=tok, telegram_chat_id=cid, telegram_interval=interval,
                   telegram_chat_tambahan=','.join(tamu),
                   telegram_aktif=bool(self.var_tg_aktif.get()), telegram_notif_gagal=bool(self.var_tg_gagal.get()))
        reset_status_baca()
        if simpan_pengaturan():
            tg_terapkan()
            log("Pengaturan disimpan & langsung diterapkan.")
            messagebox.showinfo("Pengaturan", "Pengaturan berhasil disimpan & langsung diterapkan.")
        else:
            messagebox.showerror("Pengaturan", "Gagal menyimpan pengaturan ke file. Lihat log.")

    def reset_form(self):
        if self._blok_jika_jalan():
            return
        if not messagebox.askyesno("Reset Pengaturan", "Kembalikan SEMUA pengaturan (file Excel, path aplikasi, "
                                   "jendela target, mode kecepatan, delay, retry, dan Telegram) ke nilai default?\n\n"
                                   "Bot Token, Chat ID admin & daftar tamu Telegram juga akan terhapus."):
            return
        reset_pengaturan()
        reset_nik_state()
        reset_status_baca()
        reset_ocr()
        self._isi_form()
        self.combo.set('')
        tg_terapkan()
        log("Pengaturan dikembalikan ke default.")

    def _ubah_mode(self):
        if self._blok_jika_jalan():
            self.var_mode.set(CFG['mode_kecepatan'])
            return
        mode = self.var_mode.get()
        terapkan_preset(mode)
        simpan_pengaturan()
        self._isi_form()
        log(f"Mode kecepatan diubah ke '{PRESET_INFO[mode][0]}'.")

    def pilih_excel(self):
        if self._blok_jika_jalan():
            return
        opsi = {'title': "Pilih file Excel data SKU", 'filetypes': [("Excel", "*.xlsx *.xlsm *.xls"), ("Semua File", "*.*")]}
        folder = os.path.dirname(CFG['excel_file'])
        if folder and os.path.isdir(folder):
            opsi['initialdir'] = folder
        path = filedialog.askopenfilename(**opsi)
        if not path:
            return
        CFG['excel_file'] = path
        simpan_pengaturan()
        self.var_excel.set(ringkas(path))
        log(f"File Excel diperbarui: {path}")

    def pilih_exe(self):
        if self._blok_jika_jalan():
            return
        opsi = {'title': "Pilih file aplikasi/launcher (.exe)", 'filetypes': [("Aplikasi (*.exe)", "*.exe"), ("Semua File", "*.*")]}
        folder = os.path.dirname(CFG['exe_path'])
        if folder and os.path.isdir(folder):
            opsi['initialdir'] = folder
        path = filedialog.askopenfilename(**opsi)
        if not path:
            return
        CFG['exe_path'] = path
        simpan_pengaturan()
        self.var_exe.set(ringkas(path))
        log(f"Path aplikasi diperbarui: {path}")

    def pratinjau(self):
        try:
            data = muat_data_excel()
        except FileNotFoundError:
            messagebox.showerror("Pratinjau", f"File Excel tidak ditemukan:\n{CFG['excel_file']}")
            return
        except KeyError as e:
            messagebox.showerror("Pratinjau", f"Kolom {e} tidak ditemukan di Excel. Cek nama kolom di Pengaturan.")
            return
        except Exception as e:
            messagebox.showerror("Pratinjau", f"Gagal membaca file Excel:\n{e}")
            return
        if not data:
            messagebox.showwarning("Pratinjau", "File Excel tidak berisi data SKU yang valid.")
            return
        top = tk.Toplevel(self)
        top.title("Pratinjau Data Excel")
        top.geometry("420x380")
        top.configure(bg=C_BG)
        tk.Label(top, text=f"Total baris valid: {len(data)}", bg=C_BG, fg=C_TEKS, font=F_B, anchor='w').pack(
            fill='x', padx=12, pady=(10, 4))
        fr = tk.Frame(top, bg=C_LOG)
        fr.pack(fill='both', expand=True, padx=12, pady=(0, 10))
        tv = ttk.Treeview(fr, columns=('no', 'sku', 'qty'), show='headings')
        for c, t, w in (('no', 'No', 50), ('sku', 'SKU', 190), ('qty', 'Request Stock', 110)):
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor='center')
        sb = ttk.Scrollbar(fr, orient='vertical', command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        for i, (sku, qty) in enumerate(data, 1):
            tv.insert('', 'end', values=(i, sku, qty))

    def _segarkan_state_nik(self):
        for key, nilai in (('hitung', _NIK['hitung']), ('nik_berikut', _NIK['indeks'] + 1)):
            self.ent_nikstate[key].delete(0, 'end')
            self.ent_nikstate[key].insert(0, str(nilai))

    def pratinjau_nik(self):
        try:
            daftar = muat_data_nik()
        except FileNotFoundError:
            messagebox.showerror("Pratinjau NIK", f"File Excel tidak ditemukan:\n{CFG['excel_file']}")
            return
        except Exception as e:
            messagebox.showerror("Pratinjau NIK", f"Gagal membaca file Excel:\n{e}")
            return
        if not daftar:
            messagebox.showwarning("Pratinjau NIK", f"Kolom '{CFG['kolom_nik']}' tidak ditemukan atau kosong di Excel.")
            return
        top = tk.Toplevel(self)
        top.title("Pratinjau NIK")
        top.geometry("420x360")
        top.configure(bg=C_BG)
        tk.Label(top, text=f"{len(daftar)} NIK ditemukan. Berikutnya: ke-{_NIK['indeks'] + 1}", bg=C_BG, fg=C_TEKS,
                 font=F_B, anchor='w').pack(fill='x', padx=12, pady=(10, 4))
        fr = tk.Frame(top, bg=C_LOG)
        fr.pack(fill='both', expand=True, padx=12, pady=(0, 10))
        tv = ttk.Treeview(fr, columns=('no', 'nik', 'pw', 'st'), show='headings')
        for c, t, w in (('no', 'No', 40), ('nik', 'NIK', 110), ('pw', 'Password', 80), ('st', 'Status', 110)):
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor='center')
        sb = ttk.Scrollbar(fr, orient='vertical', command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        for i, (nik, pw) in enumerate(daftar):
            status = 'sudah dipakai' if i < _NIK['indeks'] else ('BERIKUTNYA' if i == _NIK['indeks'] else 'menunggu')
            tv.insert('', 'end', values=(i + 1, nik, '\u2022\u2022\u2022\u2022\u2022\u2022' if pw else '(kosong)', status))

    def reset_urutan_nik(self):
        if self._blok_jika_jalan():
            return
        if not messagebox.askyesno("Reset Urutan NIK", "Kembalikan urutan ke NIK pertama dan hitungan SKU ke 0?"):
            return
        reset_nik_state()
        self._segarkan_state_nik()
        log("Urutan NIK & hitungan SKU di-reset.")

    def tes_ganti_nik(self):
        """Jalankan SATU kali alur ganti NIK sekarang (untuk menguji kalibrasi), tanpa memproses SKU."""
        if self._blok_jika_jalan():
            return
        try:
            daftar = muat_data_nik()
        except Exception as e:
            messagebox.showerror("Tes Ganti NIK", f"Gagal membaca NIK dari Excel:\n{e}")
            return
        if not daftar:
            messagebox.showerror("Tes Ganti NIK", f"Kolom '{CFG['kolom_nik']}' tidak ditemukan atau kosong di Excel.")
            return
        if _NIK['indeks'] >= len(daftar) and not CFG['nik_ulang']:
            messagebox.showerror("Tes Ganti NIK", "NIK sudah habis. Reset urutan NIK atau tambah NIK di Excel.")
            return
        nomor = (_NIK['indeks'] % len(daftar)) + 1
        if not messagebox.askyesno("Tes Ganti NIK", f"Program akan LOGOUT lalu LOGIN dengan NIK ke-{nomor} sekarang, "
                                   "lalu kembali ke menu Request Stock.\n\nPastikan aplikasi terbuka di halaman "
                                   "Request Stock. Tekan ESC untuk berhenti. Lanjutkan?"):
            return
        stop_event.clear()
        pause_event.clear()
        self._btn(self.b_mulai, state='disabled')
        self._btn(self.b_stop, state='normal')
        self._btn(self.b_buka, state='disabled')
        self._set_status('berjalan')
        log("Tes ganti NIK dimulai...")
        self.thread = threading.Thread(target=tes_ganti_nik_sekarang, args=(daftar,), daemon=True)
        self.thread.start()

    def buka_aplikasi(self):
        if self.thread_buka is not None and self.thread_buka.is_alive():
            return
        self._btn(self.b_buka, state='disabled')
        log("Membuka & mendeteksi aplikasi Storemode...")
        self.thread_buka = threading.Thread(target=self._buka_thread, daemon=True)
        self.thread_buka.start()

    def _buka_thread(self):
        try:
            win = jalankan_dan_deteksi()
        except Exception as e:
            win = None
            log(f"Gagal membuka aplikasi: {e}", 'ERROR')
        if win:
            log("Aplikasi berhasil terbuka & terdeteksi.")
        else:
            log("Gagal membuka/mendeteksi aplikasi. Coba buka manual lalu ulangi.", 'ERROR')
        Q.put(('buka_selesai', None))

    def tg_ambil_id(self):
        tok = self.ent_tg['telegram_token'].get().strip()
        if ':' not in tok:
            messagebox.showwarning("Telegram", "Isi Bot Token dulu (dari @BotFather).")
            return
        self.lbl_tg.configure(text="Mencari Chat ID...", fg=C_ORANYE)
        tg_ambil_chat_id(tok)

    def tg_tes_kirim(self):
        tok = self.ent_tg['telegram_token'].get().strip()
        cid = self.ent_tg['telegram_chat_id'].get().strip()
        if ':' not in tok or not cid:
            messagebox.showwarning("Telegram", "Isi Bot Token dan Chat ID dulu (gunakan 'Ambil Chat ID').")
            return
        self.lbl_tg.configure(text="Mengirim pesan uji...", fg=C_ORANYE)
        tg_tes(tok, cid)

    def tg_tamu_tambah(self):
        v = self.ent_tamu.get().strip()
        if not tg_id_valid(v):
            messagebox.showerror("Telegram", "Chat ID tamu harus berupa angka (boleh diawali tanda minus).")
            return
        admin = self.ent_tg['telegram_chat_id'].get().strip()
        if v == admin:
            messagebox.showinfo("Telegram", "Itu Chat ID admin (Anda), sudah punya akses penuh.")
            return
        if v in [str(x) for x in self.lst_tamu.get(0, 'end')]:
            messagebox.showinfo("Telegram", "Chat ID itu sudah ada di daftar tamu.")
            return
        self.lst_tamu.insert('end', v)
        self.ent_tamu.delete(0, 'end')
        self.lbl_tg.configure(text=f"Tamu {v} ditambahkan. Klik 'Simpan Pengaturan' agar berlaku.", fg=C_ORANYE)

    def tg_tamu_hapus(self):
        sel = self.lst_tamu.curselection()
        if not sel:
            messagebox.showinfo("Telegram", "Pilih dulu Chat ID tamu di daftar yang mau dihapus.")
            return
        for i in reversed(sel):
            self.lst_tamu.delete(i)
        self.lbl_tg.configure(text="Tamu dihapus. Klik 'Simpan Pengaturan' agar berlaku.", fg=C_ORANYE)

    def tg_tamu_ambil(self):
        v = _tg.get('chat_terakhir', '')
        if not v:
            messagebox.showinfo("Telegram", "Belum ada pesan dari chat yang belum terdaftar.\n\n"
                                "Minta rekan membuka bot lalu mengirim pesan apa saja. Pastikan Telegram sudah "
                                "Aktif dan tersimpan, lalu klik tombol ini lagi.")
            return
        self.ent_tamu.delete(0, 'end')
        self.ent_tamu.insert(0, v)
        self.lbl_tg.configure(text=f"Chat ID {v} terisi di kolom tamu. Klik 'Tambah' lalu 'Simpan Pengaturan'.",
                              fg=C_HIJAU)

    def tg_panduan(self):
        top = tk.Toplevel(self)
        top.title("Cara Menghubungkan Telegram")
        top.geometry("500x470")
        top.configure(bg=C_BG)
        kotak = tk.Text(top, bg=C_LOG, fg=C_TEKS, font=F_N, wrap='word', relief='flat', bd=0, padx=10, pady=10)
        kotak.pack(fill='both', expand=True, padx=12, pady=12)
        kotak.insert('1.0', PANDUAN_TELEGRAM)
        kotak.configure(state='disabled')

    def _bangun_kalibrasi(self):
        sc = self._halaman('kalibrasi', "Kalibrasi", bisa_gulir=True)

        k0 = kartu(sc, "Cara Kalibrasi")
        k0.pack(fill='x', pady=(0, 8))
        for t in ("1.  Pilih jendela target (sekali saja, tersimpan otomatis).",
                  "2.  Klik 'Tangkap', lalu SEGERA arahkan mouse ke tengah kotak yang dimaksud "
                  "(hitung mundur 3 detik, ada bunyi bip).",
                  "3.  Request Stock: tengah kotak isian. Submit: tengah tombol (abu-abu saat qty kosong, oranye saat terisi). "
                  "Area notifikasi: tempat tulisan 'Request Stock success' muncul (bawaan: seluruh jendela). "
                  "Klik 'Simpan Kalibrasi', lalu 'Tes Deteksi Submit'.",
                  "4.  Alur ganti NIK (kartu 3): siapkan halamannya dulu di aplikasi (mis. buka halaman Profil dan gulir "
                  "sampai tombol Logout terlihat; klik ikon Headset agar menu terbuka), baru klik 'Tangkap' dan arahkan "
                  "mouse. Gunakan 'Tes Ganti NIK Sekarang' di Pengaturan untuk menguji alurnya."):
            self._label_wrap(k0, t).pack(fill='x', padx=12, pady=1)
        tk.Frame(k0, bg=C_CARD, height=6).pack()

        k1 = kartu(sc, "1. Jendela Target")
        k1.pack(fill='x', pady=(0, 8))
        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=3)
        tk.Label(r, text="Cari", width=8, anchor='w', bg=C_CARD, fg=C_TEKS, font=F_S).pack(side='left')
        self.var_cari = tk.StringVar()
        self.var_cari.trace_add('write', lambda *a: self._terapkan_filter())
        e_cari = tentry(r)
        e_cari.configure(textvariable=self.var_cari)
        e_cari.pack(side='left', fill='x', expand=True, ipady=3)
        tbtn(r, "Refresh", self._refresh_jendela, C_ABU, font=F_S, pady=2).pack(side='left', padx=(6, 0))

        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=3)
        tk.Label(r, text="Jendela", width=8, anchor='w', bg=C_CARD, fg=C_TEKS, font=F_S).pack(side='left')
        self.combo = ttk.Combobox(r, values=[], state='readonly')
        self.combo.pack(side='left', fill='x', expand=True)
        self.combo.bind('<<ComboboxSelected>>', lambda e: self._pilih_jendela(self.combo.get()))
        self.combo.bind('<MouseWheel>', lambda e: 'break')

        self.var_relevan = tk.BooleanVar(value=True)
        self._saklar(k1, "Hanya kandidat relevan (disarankan)", self.var_relevan,
                     self._terapkan_filter).pack(anchor='w', padx=12, pady=3)
        r = tk.Frame(k1, bg=C_CARD)
        r.pack(fill='x', padx=12, pady=3)
        tbtn(r, "Cek Target", self.cek_target, C_BIRU, font=F_S, pady=3).pack(side='left')
        tbtn(r, "Deteksi Otomatis", self.deteksi_otomatis, C_ABU, font=F_S, pady=3).pack(side='left', padx=6)
        self.lbl_target = self._label_wrap(k1, "Jendela target: belum dicek.", fg=C_MERAH)
        self.lbl_target.pack(fill='x', padx=12, pady=(4, 8))

        k2 = kartu(sc, "2. Posisi Klik & Area Verifikasi")
        k2.pack(fill='x', pady=(0, 8))
        self.var_kal, self.dot = {}, {}
        self._baris_kalibrasi(k2, DAFTAR_KALIBRASI, 28)
        tk.Frame(k2, bg=C_CARD, height=6).pack()

        k3 = kartu(sc, "3. Alur Ganti NIK (Back, Profil, Logout, Login, Headset)")
        k3.pack(fill='x', pady=(0, 8))
        self._baris_kalibrasi(k3, DAFTAR_KALIBRASI_NIK, 34)
        tk.Frame(k3, bg=C_CARD, height=6).pack()
        self._isi_kalibrasi_target()

        bt = tk.Frame(sc, bg=C_BG)
        bt.pack(fill='x', pady=(2, 8))
        tbtn(bt, "\u2713 Simpan Kalibrasi", self.simpan_kal, C_HIJAU, pady=7).pack(side='left')
        tbtn(bt, "Reset ke Default", self.reset_kal, C_ABU, pady=7).pack(side='left', padx=8)
        tbtn(bt, "Tes Deteksi Submit", self.tes_verifikasi, C_BIRU, pady=7).pack(side='left')

    def _baris_kalibrasi(self, k, daftar, lebar_label):
        for nama, label, jenis in daftar:
            r = tk.Frame(k, bg=C_CARD)
            r.pack(fill='x', padx=12, pady=3)
            d = tk.Label(r, text="\u25CB", width=2, bg=C_CARD, fg=C_MUTED, font=F_B)
            d.pack(side='left')
            self.dot[nama] = d
            tk.Label(r, text=label, width=lebar_label, anchor='w', bg=C_CARD, fg=C_TEKS, font=F_S).pack(side='left')
            v = tk.StringVar()
            self.var_kal[nama] = v
            tk.Label(r, textvariable=v, width=14 if jenis == 'titik' else 24, anchor='w', bg=C_CARD, fg=C_BIRU,
                     font=F_MONO).pack(side='left')
            if jenis == 'titik':
                tbtn(r, "Tangkap (3d)", lambda n=nama: self._tangkap(n), C_BIRU, font=F_S, pady=2).pack(side='left')
            else:
                r2 = tk.Frame(k, bg=C_CARD)
                r2.pack(fill='x', padx=36, pady=(0, 3))
                tbtn(r2, "Kiri-Atas (3d)", lambda n=nama: self._tangkap(n, 'ka'), C_BIRU, font=F_S, pady=2).pack(side='left')
                tbtn(r2, "Kanan-Bawah (3d)", lambda n=nama: self._tangkap(n, 'kb'), C_BIRU, font=F_S, pady=2).pack(
                    side='left', padx=5)

    @staticmethod
    def _fmt(n):
        if len(n) == 2:
            return f"({n[0]:.3f}, {n[1]:.3f})"
        return f"({n[0]:.2f},{n[1]:.2f})-({n[2]:.2f},{n[3]:.2f})"

    def _isi_kalibrasi_target(self):
        for nama, _l, _j in SEMUA_KAL:
            self.var_kal[nama].set(self._fmt(KAL[nama]))
            self.dot[nama].configure(text="\u25CB", fg=C_MUTED)
        self.nilai_baru = {}
        self.combo.set(CFG['window_title'])

    def _refresh_jendela(self):
        try:
            self._semua = sorted({t for t in gw.getAllTitles() if t and t.strip() and bukan_gui(t)})
        except Exception:
            self._semua = []
        self._terapkan_filter()

    def _terapkan_filter(self):
        daftar = list(self._semua)
        if self.var_relevan.get():
            rel = [t for t in daftar if cocok(t, WSA_KEYWORDS)]
            if CFG['window_title'] and CFG['window_title'] in daftar and CFG['window_title'] not in rel:
                rel.append(CFG['window_title'])
            daftar = sorted(rel)
        kw = self.var_cari.get().strip().lower()
        if kw:
            daftar = [t for t in daftar if kw in t.lower()]
        self.combo['values'] = daftar
        self.combo.set(CFG['window_title'] if CFG['window_title'] in daftar else '')

    def _pilih_jendela(self, judul):
        if not judul or self._blok_jika_jalan():
            return
        CFG['window_title'] = judul
        simpan_pengaturan()
        log(f"Jendela target diperbarui: '{judul}'")
        self.cek_target()

    def deteksi_otomatis(self):
        if self._blok_jika_jalan():
            return
        CFG['window_title'] = ''
        simpan_pengaturan()
        self.combo.set('')
        self._terapkan_filter()
        log("Kembali memakai deteksi otomatis (kata kunci bawaan).")
        self.cek_target()

    def cek_target(self):
        if self._blok_jika_jalan():
            return None
        stop_event.clear()
        pause_event.clear()
        try:
            win = dapatkan_jendela(kata_kunci())
        except KeyboardInterrupt:
            win = None
        self.win_target = win
        if win is None:
            self.lbl_target.configure(text="\u2717  Jendela target TIDAK ditemukan. Pastikan aplikasi sudah "
                                           "terbuka & sesuai pilihan di atas.", fg=C_MERAH)
        else:
            self.lbl_target.configure(text=f"\u2713  Jendela target aktif: '{win.title}' ({win.width}x{win.height}).",
                                      fg=C_HIJAU)
        return win

    def _tangkap(self, nama, sisi=None):
        if self._blok_jika_jalan():
            return
        if self.win_target is None and self.cek_target() is None:
            messagebox.showwarning("Kalibrasi", "Jendela target belum ditemukan. Buka aplikasi lalu cek target dulu.")
            return
        self._hitung_mundur(3, nama, sisi)

    def _hitung_mundur(self, detik, nama, sisi=None):
        if detik <= 0:
            self._ambil_posisi(nama, sisi)
            return
        self.lbl_target.configure(text=f"Arahkan mouse ke posisi target... ({detik})", fg=C_ORANYE)
        if winsound:
            try:
                winsound.Beep(900, 80)
            except Exception:
                pass
        self.after(1000, lambda: self._hitung_mundur(detik - 1, nama, sisi))

    def _ambil_posisi(self, nama, sisi=None):
        win = self.win_target
        try:
            x, y = pyautogui.position()
            rx = min(max((x - win.left) / win.width, 0.0), 1.0) if win.width else 0.0
            ry = min(max((y - win.top) / win.height, 0.0), 1.0) if win.height else 0.0
        except Exception as e:
            messagebox.showerror("Kalibrasi", f"Gagal membaca posisi mouse/jendela: {e}")
            return
        if sisi is None:
            nilai = (round(rx, 4), round(ry, 4))
        else:
            x1, y1, x2, y2 = self.nilai_baru.get(nama) or KAL[nama]
            if sisi == 'ka':
                x1, y1 = rx, ry
            else:
                x2, y2 = rx, ry
            nilai = tuple(round(v, 4) for v in (x1, y1, x2, y2))
        self.nilai_baru[nama] = nilai
        self.var_kal[nama].set(self._fmt(nilai))
        self.dot[nama].configure(text="\u2713", fg=C_HIJAU)
        self.lbl_target.configure(text="\u2713  Posisi ditangkap.", fg=C_HIJAU)

    def simpan_kal(self):
        if self._blok_jika_jalan():
            return
        if not self.nilai_baru:
            messagebox.showinfo("Kalibrasi", "Belum ada posisi baru yang ditangkap.")
            return
        for nama, nilai in self.nilai_baru.items():
            if len(nilai) == 4 and (nilai[2] <= nilai[0] or nilai[3] <= nilai[1]):
                messagebox.showerror("Kalibrasi", "Area tidak valid: sudut Kanan-Bawah harus berada di kanan-bawah "
                                                  "sudut Kiri-Atas.")
                return
        if simpan_kalibrasi_gabungan(self.nilai_baru):
            muat_kalibrasi()
            self.nilai_baru = {}
            log("Kalibrasi baru disimpan & langsung diterapkan.")
            messagebox.showinfo("Kalibrasi", "Kalibrasi berhasil disimpan & langsung diterapkan.")
        else:
            messagebox.showerror("Kalibrasi", "Gagal menyimpan kalibrasi ke file. Lihat log.")

    def tes_verifikasi(self):
        """Tampilkan apa yang dibaca OCR di area notifikasi & status warna tombol Submit saat ini."""
        if self._blok_jika_jalan():
            return
        win = self.cek_target()
        if win is None:
            messagebox.showwarning("Tes Deteksi Submit", "Jendela target belum ditemukan. Buka aplikasi dulu.")
            return
        self.update()
        time.sleep(0.4)
        try:
            teks = baca_teks_ocr(ambil_region(win, KAL['REGION_NOTIF']))
            warna = _warna(win, _titik_sampel_submit())
            halaman = deteksi_halaman(win)
        except Exception as e:
            messagebox.showerror("Tes Deteksi Submit", f"Gagal mengambil tangkapan layar: {e}")
            return
        if teks is None:
            ocr_txt = "OCR tidak tersedia. Pasang Tesseract dan isi path tesseract.exe di Pengaturan."
            kata = "-"
        else:
            ocr_txt = teks[:400] or "(tidak ada teks terbaca -- cek area notifikasi di Kalibrasi)"
            kata = "TERDETEKSI" if _hitung(teks, _kata(CFG['kata_sukses'])) else "tidak ada saat ini"
        nama = {'aktif': 'ORANYE (aktif)', 'nonaktif': 'ABU-ABU (non-aktif)'}.get(status_warna(warna), 'tidak dikenali')
        nama_hal = ({'reqstock': 'Request Stock', 'home': 'Beranda', 'profil': 'Profil', 'login': 'Login Sales'}.get(halaman)
                    or ('OCR tidak tersedia' if halaman is None else 'tidak dikenali'))
        messagebox.showinfo("Tes Deteksi Submit",
                            f"Teks terbaca di area notifikasi:\n{ocr_txt}\n\nKata sukses: {kata}\n\n"
                            f"Warna tombol Submit: {_fmt_rgb(warna)} -> {nama}\n"
                            f"Halaman Storemode terdeteksi: {nama_hal}\n"
                            "(Isi qty dulu lalu tes lagi: tombol seharusnya berubah dari abu-abu ke oranye.)")

    def reset_kal(self):
        if self._blok_jika_jalan():
            return
        if not messagebox.askyesno("Reset Kalibrasi", "Kembalikan semua posisi klik ke nilai bawaan (default)?"):
            return
        reset_kalibrasi()
        self._isi_kalibrasi_target()
        log("Kalibrasi dikembalikan ke nilai bawaan (default).")

    def _bangun_riwayat(self):
        f = tk.Frame(self.konten, bg=C_BG)
        self.hal['riwayat'] = f
        atas = tk.Frame(f, bg=C_BG)
        atas.pack(fill='x', pady=(0, 8))
        tk.Label(atas, text="Riwayat SKU", bg=C_BG, fg=C_TEKS, font=F_T, anchor='w').pack(side='left')
        tbtn(atas, "Hapus", self.hapus_riwayat, C_ABU, font=F_S, pady=3).pack(side='right')

        fr = tk.Frame(f, bg=C_LOG)
        fr.pack(fill='both', expand=True)
        self.tv = ttk.Treeview(fr, columns=('waktu', 'sku', 'qty', 'status'), show='headings')
        for c, t, w in (('waktu', 'Waktu', 130), ('sku', 'SKU', 110), ('qty', 'Qty', 50), ('status', 'Status', 110)):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor='center', stretch=True)
        sb = ttk.Scrollbar(fr, orient='vertical', command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        self.tv.tag_configure('SUKSES', foreground='#58d68d')
        self.tv.tag_configure('GAGAL', foreground='#ff6b6b')

    def _tambah_riwayat(self, waktu, sku, qty, status):
        tag = 'SUKSES' if 'SUKSES' in status.upper() else 'GAGAL'
        self.tv.insert('', 'end', values=(waktu, sku, qty, status), tags=(tag,))
        anak = self.tv.get_children()
        if len(anak) > 300:
            self.tv.delete(*anak[:len(anak) - 300])

    def _muat_history_awal(self):
        for b in muat_history_terakhir():
            if len(b) >= 4:
                self._tambah_riwayat(b[0], b[1], b[2], b[3])
        if self.tv.get_children():
            self.tv.yview_moveto(1.0)

    def hapus_riwayat(self):
        if self._blok_jika_jalan():
            return
        if not self.tv.get_children() and not os.path.exists(HISTORY_FILE):
            messagebox.showinfo("Hapus Riwayat", "Riwayat memang sudah kosong.")
            return
        if not messagebox.askyesno("Hapus Riwayat", "Yakin menghapus SEMUA riwayat SKU (tampilan & file di disk)?\n"
                                   "Progres 'Lanjutkan' juga akan direset. Tidak bisa dibatalkan."):
            return
        self.tv.delete(*self.tv.get_children())
        hapus_progres()
        self._set_progress(0, 0)
        if hapus_history_disk():
            log("Riwayat SKU berhasil dihapus.")
        else:
            messagebox.showerror("Hapus Riwayat", f"Tampilan dikosongkan, tapi gagal menghapus file:\n{HISTORY_FILE}")

    def mulai(self):
        if self._jalan():
            return
        if not os.path.exists(CFG['excel_file']):
            messagebox.showerror("Tidak Bisa Mulai", f"File Excel tidak ditemukan:\n{CFG['excel_file']}\n\n"
                                 "Pilih file Excel di menu Pengaturan.")
            return
        indeks = 0
        p = muat_progres()
        if p and p.get('sudah_diproses', 0) > 0:
            pilihan = messagebox.askyesnocancel(
                "Lanjutkan Progres?",
                f"Ditemukan progres tersimpan:\n  Sudah diproses : {p.get('sudah_diproses')} dari {p.get('total', '?')} SKU\n"
                f"  SKU terakhir   : {p.get('sku_terakhir', '-')}\n\n"
                "Yes = lanjutkan dari sesudahnya\nNo = mulai dari SKU nomor 1\nCancel = batal")
            if pilihan is None:
                return
            if pilihan:
                indeks = int(p['sudah_diproses'])
            else:
                hapus_progres()
        self._mulai_inti(indeks)

    def _mulai_telegram(self, mode):
        """Dipanggil dari perintah Telegram (/mulai atau /lanjutkan) -- tanpa dialog."""
        if self._jalan():
            return
        if not os.path.exists(CFG['excel_file']):
            tg_kirim(f"\u274C File Excel tidak ditemukan:\n{CFG['excel_file']}")
            return
        indeks = 0
        if mode == 'lanjut':
            p = muat_progres()
            if p and p.get('sudah_diproses', 0) > 0:
                indeks = int(p['sudah_diproses'])
            else:
                tg_kirim("Tidak ada progres tersimpan, memulai dari SKU nomor 1.")
        else:
            hapus_progres()
        log(f"Automasi dimulai dari Telegram (dari SKU ke-{indeks + 1}).")
        self._mulai_inti(indeks)

    def _mulai_inti(self, indeks):
        if self._jalan():
            return
        RUN['status'] = 'berjalan'
        stop_event.clear()
        pause_event.clear()
        self._btn(self.b_mulai, state='disabled')
        self._btn(self.b_jeda, state='normal', text="\u23F8  Jeda", warna=C_ORANYE)
        self._btn(self.b_stop, state='normal')
        self._btn(self.b_buka, state='disabled')
        self._set_status('berjalan')
        self._set_progress(0, 0)
        self.val['sku'].configure(text='-')
        self.thread = threading.Thread(target=jalankan_automasi, args=(indeks,), daemon=True)
        self.thread.start()

    def toggle_jeda(self):
        if not self._jalan():
            return
        if pause_event.is_set():
            pause_event.clear()
        else:
            pause_event.set()
        self._tampil_jeda(pause_event.is_set())
        tg_kirim("\u23F8 Automasi dijeda (dari komputer)." if pause_event.is_set()
                 else "\u25B6\uFE0F Automasi dilanjutkan (dari komputer).")

    def _tampil_jeda(self, jeda):
        if jeda:
            self._btn(self.b_jeda, text="\u25B6  Lanjut", warna=C_BIRU)
            self._set_status('dijeda')
            log(f"Dijeda. Tekan Lanjut atau [{PAUSE_KEY.upper()}] untuk melanjutkan.", 'WARN')
        else:
            self._btn(self.b_jeda, text="\u23F8  Jeda", warna=C_ORANYE)
            self._set_status('berjalan')
            log("Dilanjutkan kembali.")

    def berhenti(self):
        if not self._jalan():
            return
        pause_event.clear()
        stop_event.set()
        self._btn(self.b_jeda, state='disabled', text="\u23F8  Jeda", warna=C_ORANYE)
        self._btn(self.b_stop, state='disabled')
        self._set_status('berhenti')
        log("Menghentikan proses, mohon tunggu...", 'WARN')

    def _daftar_hotkey(self):
        try:
            keyboard.add_hotkey(STOP_KEY, self._hk_stop)
            keyboard.add_hotkey(PAUSE_KEY, self._hk_jeda)
        except Exception as e:
            log(f"Gagal mendaftarkan hotkey global (coba jalankan sebagai Administrator): {e}", 'WARN')

    def _hk_stop(self):
        if self._jalan() and not stop_event.is_set():
            pause_event.clear()
            stop_event.set()
            Q.put(('hk_stop', None))

    def _hk_jeda(self):
        if self._jalan() and not stop_event.is_set():
            if pause_event.is_set():
                pause_event.clear()
            else:
                pause_event.set()
            Q.put(('jeda', pause_event.is_set()))
            tg_kirim("\u23F8 Automasi dijeda (hotkey)." if pause_event.is_set()
                     else "\u25B6\uFE0F Automasi dilanjutkan (hotkey).")

    def _pompa_antrian(self):
        try:
            for _ in range(100):
                jenis, data = Q.get_nowait()
                if jenis == 'log':
                    self._tulis_log(*data)
                elif jenis == 'progress':
                    self._set_progress(*data)
                elif jenis == 'sku':
                    self.val['sku'].configure(text=str(data))
                elif jenis == 'history':
                    sku, qty, status = data
                    self._tambah_riwayat(datetime.now().strftime('%Y-%m-%d %H:%M:%S'), sku, qty, status)
                    self.tv.yview_moveto(1.0)
                elif jenis == 'jeda':
                    self._tampil_jeda(data)
                elif jenis == 'hk_stop':
                    self._btn(self.b_jeda, state='disabled', text="\u23F8  Jeda", warna=C_ORANYE)
                    self._btn(self.b_stop, state='disabled')
                    self._set_status('berhenti')
                elif jenis == 'buka_selesai':
                    self._btn(self.b_buka, state='normal')
                elif jenis == 'tg_mulai':
                    self._mulai_telegram(data)
                elif jenis == 'tg_status':
                    kode, teks = data
                    warna = {'OK': C_HIJAU, 'ERROR': C_MERAH}.get(kode, C_MUTED)
                    self.lbl_tg.configure(text=f"Status: {teks}", fg=warna)
                    log(f"Telegram: {teks}", 'ERROR' if kode == 'ERROR' else 'INFO')
                elif jenis == 'tg_chatid':
                    if data[0] == 'OK':
                        self.ent_tg['telegram_chat_id'].delete(0, 'end')
                        self.ent_tg['telegram_chat_id'].insert(0, data[1])
                        self.lbl_tg.configure(text=f"Chat ID ditemukan: {data[1]} (klik Simpan Pengaturan)", fg=C_HIJAU)
                    else:
                        self.lbl_tg.configure(text=data[1], fg=C_MERAH)
                        messagebox.showwarning("Telegram", data[1])
                elif jenis == 'tg_hasil':
                    (messagebox.showinfo if data[0] else messagebox.showerror)("Telegram", data[1])
                    self.lbl_tg.configure(text=("Pesan uji terkirim." if data[0] else data[1]),
                                          fg=C_HIJAU if data[0] else C_MERAH)
                elif jenis == 'tg_restart':
                    tg_terapkan()
                elif jenis == 'selesai':
                    pause_event.clear()
                    stop_event.clear()
                    self._btn(self.b_mulai, state='normal')
                    self._btn(self.b_jeda, state='disabled', text="\u23F8  Jeda", warna=C_ORANYE)
                    self._btn(self.b_stop, state='disabled')
                    self._btn(self.b_buka, state='normal')
                    self._set_status('gagal' if data else 'selesai')
                    self._segarkan_state_nik()
        except queue.Empty:
            pass
        finally:
            self.after(200, self._pompa_antrian)

    def _tutup(self):
        if self._jalan():
            if not messagebox.askyesno("Konfirmasi", "Proses automasi masih berjalan. Hentikan dan tutup aplikasi?"):
                return
            pause_event.clear()
            stop_event.set()
        try:
            keyboard.unhook_all_hotkeys()
        except Exception:
            pass
        tg_hentikan()
        self.destroy()


def main():
    muat_kalibrasi()
    muat_pengaturan()
    muat_nik_state()
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()
