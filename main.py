import os
import json
import logging
import re
from datetime import datetime, timedelta
from threading import Thread
from flask import Flask
import io
import openpyxl
import locale
from zoneinfo import ZoneInfo
from collections import defaultdict
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters, CallbackQueryHandler
import firebase_admin
from firebase_admin import credentials, db

# --- Setup logging ---
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

# Atur locale ke bahasa Indonesia untuk nama hari dan bulan
try:
    locale.setlocale(locale.LC_TIME, 'id_ID.UTF-8')
except locale.Error:
    logger.warning("Locale 'id_ID.UTF-8' not supported. Day/month names might be in English.")

# --- Bagian untuk server web agar bot tetap aktif ---
app = Flask(__name__)

@app.route('/')
def home():
    """Halaman web sederhana untuk menjaga layanan tetap aktif."""
    return "Bot is alive and running."

def run_flask():
    """Menjalankan server Flask di host dan port yang sesuai untuk Render."""
    # Render menyediakan variabel PORT secara otomatis
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port)

def start_server_thread():
    """Memulai server Flask di thread terpisah agar tidak mengganggu bot."""
    server_thread = Thread(target=run_flask)
    server_thread.start()
    logging.info("Keep-alive server started.")

# --- Kode Bot Anda dimulai dari sini ---

# --- KONFIGURASI AMAN (diambil dari Environment Variables) ---
TELEGRAM_TOKEN = os.environ.get('TELEGRAM_TOKEN')
FIREBASE_DATABASE_URL = os.environ.get('FIREBASE_DATABASE_URL')
ADMIN_IDS_STRING = os.environ.get('ADMIN_IDS', '')
FIREBASE_KEY_JSON_STRING = os.environ.get('FIREBASE_KEY_JSON')

if not all([TELEGRAM_TOKEN, FIREBASE_DATABASE_URL, ADMIN_IDS_STRING, FIREBASE_KEY_JSON_STRING]):
    logger.critical("FATAL: Environment variables are not set. Bot cannot start.")
    exit() # Hentikan eksekusi jika variabel penting tidak ada

ADMIN_IDS = [int(admin_id) for admin_id in ADMIN_IDS_STRING.split(',') if admin_id]

# --- KONEKSI KE FIREBASE REALTIME DATABASE ---
try:
    if not firebase_admin._apps:
        try:
            firebase_key_dict = json.loads(FIREBASE_KEY_JSON_STRING)
            cred = credentials.Certificate(firebase_key_dict)
            firebase_admin.initialize_app(cred, {'databaseURL': FIREBASE_DATABASE_URL})
            logger.info("Successfully connected to Firebase Realtime Database.")
        except json.JSONDecodeError as e:
            logger.error(f"FAILED to parse FIREBASE_KEY_JSON. Check JSON format in your environment variables. Error: {e}")
            raise ValueError("Invalid Firebase JSON key.") from e
except Exception as e:
    logger.error(f"FAILED to connect to Firebase: {e}")

# --- DAFTAR NAMA AWAL ---
NAMA_AWAL_LIST = [
    "ABDUL AZIZ, S.E", "ABDUL GHAFUR, Lc", "ACHMAD IBNU HILWANI, S.Kom", "AFWAN MA'RUF, Lc",
    "AHMAD GHOZI AINUL HAQ", "AHMAD IMRON SAPUTRA, S.Pd", "AHMAD IN'AMUL RIDLO", "AHMAD ROFII",
    "AHMAD TAUFIQ", "AHMAD THURSINA ROJA", "AKBAR ADITIA", "AMIRUL HABIB", "BAHARUDIN",
    "BAYU PANGESTU", "CYBIL YOSARA", "DAHRYAN AZHARUL TRIANDI", "DANIEL MAKARIM", "DEDY WAHYUDI",
    "DWI FAJRI RAHMANDIKA", "FAJAR SATRIA", "FARUQ ALFIKRI MUCHTAR", "FATIH MUZZAMMIL JIDDAN",
    "GIBRAN KESUMA ABDULLAH SAEPUDIN", "HADITSA RAMDHAN", "HARDIKA SAPUTRA", "HELGA ALIF SEPTIANA",
    "IBNU ABDILLAH SUFI", "LAMRI MUAMMAR QADHAFI", "M RIZQY SAPUTRA", "M. SAMSUL MA'ARIF",
    "MANHARUL LATIF, S.Pd", "MANSYUR ROIS, S.Pd", "MARWAN MUZAKIR", "MATURIDI IBROHIM, S.Pd",
    "MOCH FAJRI ZULIANSYAH", "MOCH. IRFAN KAMIL", "MOH ULIL ABSOR",
    "MOHAMMAD ABDULLAH MOHSIN MUSA ALNAGEEB", "MOHAMMAD ARYA RACHMAN", "MU'AMMAR RIFQY WAHYUDIN",
    "MUCHAMAD ZAINAL MUTTAQIN, M.Pd", "MUHAMAD ALAWY TAUFIQURAHMAN", "MUHAMAD FADLY RAMDANI",
    "MUHAMAD HASYIM NUGROHO", "MUHAMAD RAIHAN", "MUHAMAD WILDAN MAULANA", "MUHAMMAD ALIEF PRATAMA",
    "MUHAMMAD AULIA RAHMAN", "MUHAMMAD BILAL ATTHALLAH", "MUHAMMAD DESTA PRATAMA",
    "MUHAMMAD ERGA FIRMANSYAH", "MUHAMMAD GYMNASTIAR SIDIQ", "MUHAMMAD HAMDHANI",
    "MUHAMMAD IMAM NAWAWI", "MUHAMMAD JAFAR SHADIK", "MUHAMMAD KURNYA RODJAK", "MUHAMMAD LUTHFI",
    "MUHAMMAD MUHDI NABIL SOBARI, B.Sc", "MUHAMMAD NABHAN", "MUHAMMAD NAJMI NURUL HADI",
    "MUHAMMAD NASRUDDIN, S.Pd", "MUHAMMAD NAZRIL MAULANA ILHAM", "MUHAMMAD RAFLI", "MUHAMMAD RAFLY",
    "MUHAMMAD RAIHAN", "MUHAMMAD RAYHAAN SAEPUDIN", "MUHAMMAD ROBITHUL ATIQ",
    "MUHAMMAD THORIQ ANDIKA", "MUHAMMAD WILDAN ARSYAD", "MUIZ AZMI GHIFARI", "NAUFAL AZH ZHARFAN",
    "NAUFAL UBADA", "RADEN MOHAMAD HAIKAL", "RALDIN FAHMI IRGIANSYAH", "RANGGA ALMAHDOR",
    "RIZKY ABDUL MANAF", "SAIPUL MAHDI NASUTION", "SAYYIDI MUHAMMAD MURSYIDI",
    "SEPTIAN WAHYUDIN, S.Pd", "SEPTIYADI", "SYAHRIL FADILAH, S.Pd", "SYAHRUL RAMADHAN",
    "SYAKIR RAMDHONI", "ZAKI MAULANA, S.Pd", "ZIAUL HAQ"
]

# --- FUNGSI-FUNGSI LOGIKA BOT ---

def normalize_sholat(keyword: str) -> str | None:
    """Mengubah variasi nama sholat ke bentuk standar."""
    k = keyword.lower()
    if k in ['subuh', 'sbh', 'shubuh']: return 'Subuh'
    if k in ['maghrib', 'magrib', 'mgrb', 'magrb']: return 'Maghrib'
    if k in ['isya', 'isa']: return 'Isya'
    return None

def normalize_name_key(name: str) -> str:
    """Membuat kunci yang konsisten untuk nama (lowercase, tanpa spasi, dan tanpa karakter ilegal)."""
    # Menghapus spasi dan karakter ilegal untuk kunci Firebase (.[],#$)
    name_cleaned = re.sub(r'[\s.\[\],#$]', '', name)
    return name_cleaned.lower()

def resolve_name(name_to_check, master_data, all_full_names):
    """
    Mencoba mencocokkan string nama ke nama lengkap dari data master.
    Mengembalikan tuple: (status, hasil)
    status: 'SUCCESS', 'AMBIGUOUS', 'NOT_FOUND'
    hasil: Nama lengkap, daftar nama yang mungkin, atau None
    """
    # 1. Pencocokan tepat (paling andal)
    normalized_key = normalize_name_key(name_to_check)
    if normalized_key in master_data:
        return ('SUCCESS', master_data[normalized_key])

    # 2. Pencocokan sebagian (pencarian substring)
    matches = [full_name for full_name in all_full_names if name_to_check.lower() in full_name.lower()]

    if len(matches) == 1:
        return ('SUCCESS', matches[0])
    elif len(matches) > 1:
        return ('AMBIGUOUS', matches)
    else:
        return ('NOT_FOUND', None)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Mengirim pesan selamat datang dengan format baru."""
    user = update.effective_user
    pesan_selamat_datang = (
        f"Assalamualaikum {user.mention_html()}! Kirim pesan perizinan ke grup ini dan saya akan mencatatnya secara otomatis.\n\n"
        "Setelah kode izin (I/D/K), urutan penulisan Nama, Alasan, Sholat, dan Tanggal bisa bebas, dipisahkan dengan garis miring (/).\n\n"
        "Anda bisa menyertakan tanggal (format <b>DDMMYYYY</b>) jika izin berlaku untuk hari lain.\n\n"
        "<b>Perintah Admin:</b>\n"
        "<code>/rekap</code> - Menampilkan menu rekap.\n"
        "<code>/hapus DDMMYYYY</code> - Menghapus rekap tanggal tertentu.\n"
        "<code>/daftarkan Nama Lengkap = variasi1</code> - Mengajari bot variasi nama.\n"
        "<code>/uploadnama</code> - Mengunggah daftar nama dari file Excel.\n"
        "<code>/seednames</code> - Menambahkan daftar nama awal ke database.\n"
        "<code>/ceknama</code> - Membandingkan nama di DB dengan daftar nama awal.\n"
        "<code>/updatenames</code> - Memperbarui nama di rekap agar sesuai master.\n"
        "<code>/sesuaikannama</code> - <b>(HATI-HATI)</b> Menghapus semua nama & mengganti dengan daftar baru.\n\n"
        "--- <b>FORMAT PERIZINAN</b> ---\n\n"
        "<b>1. Izin Sholat Jama'ah (Kode: I)</b>\n"
        "<code>I/Nama/Alasan/Sholat/DDMMYYYY</code> (Urutan bebas)\n"
        "*(Nama & Sholat bisa lebih dari satu, pisahkan dengan `dan`, `&`, koma, spasi, titik, atau strip)*\n"
        "Contoh: <code>I/Ahmad dan Budi/Sakit/Subuh, Isya</code>\n"
        "Contoh acak: <code>I/17082024/Ahmad/Isya/Sakit</code>\n\n"
        "<b>2. Izin Keluar Area (Kode: D)</b>\n"
        "<code>D/Nama/Alasan/DDMMYYYY</code> (Urutan bebas)\n\n"
        "<b>3. Izin Kegiatan (Kode: K)</b>\n"
        "<code>K/Nama/Alasan/DDMMYYYY</code> (Urutan bebas)"
    )
    await update.message.reply_html(pesan_selamat_datang)

async def daftarkan(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Perintah admin untuk mendaftarkan nama lengkap dan variasinya."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini."); return

    command_text = " ".join(context.args)
    if '=' not in command_text:
        await update.message.reply_text("Format salah. Gunakan: `/daftarkan Nama Lengkap = variasi1, variasi2`"); return

    parts = command_text.split('=', 1)
    nama_lengkap = parts[0].strip()
    variations_str = parts[1].strip()

    if not nama_lengkap or not variations_str:
        await update.message.reply_text("Nama lengkap dan variasi tidak boleh kosong."); return

    variations = [v.strip() for v in variations_str.split(',') if v.strip()]

    try:
        ref_master = db.reference('nama_master')
        updates = {}
        updates[normalize_name_key(nama_lengkap)] = nama_lengkap
        for v in variations:
            updates[normalize_name_key(v)] = nama_lengkap

        ref_master.update(updates)

        pesan_konfirmasi = f"✅ Berhasil mendaftarkan:\n<b>{nama_lengkap}</b>\n\nDengan variasi:\n- " + "\n- ".join(variations)
        await update.message.reply_html(pesan_konfirmasi)
        logger.info(f"Admin {user_id} mendaftarkan nama: {nama_lengkap} dengan variasi {variations}")
    except Exception as e:
        logger.error(f"Gagal mendaftarkan nama: {e}")
        await update.message.reply_text("Terjadi kesalahan saat menyimpan ke database.")

async def upload_nama_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Meminta admin untuk mengunggah file Excel berisi daftar nama."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini."); return

    context.user_data['awaiting_name_file'] = True
    await update.message.reply_text(
        "Silakan unggah file Excel (.xlsx) dengan format:\n"
        "<b>Kolom A:</b> Nama Lengkap\n"
        "<b>Kolom B:</b> Variasi (pisahkan dengan koma)\n\n"
        "Contoh: `Raden Muhammad Haikal` di Kolom A, `haikal, raden haikal` di Kolom B.",
        parse_mode='HTML'
    )

async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani unggahan file Excel untuk daftar nama."""
    if not context.user_data.get('awaiting_name_file'):
        return

    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        return

    context.user_data['awaiting_name_file'] = False # Reset state

    doc = update.message.document
    if not doc.file_name or not doc.file_name.lower().endswith('.xlsx'):
        await update.message.reply_text("File yang diunggah harus dalam format .xlsx. Silakan coba lagi.")
        return

    file_obj = await doc.get_file()
    file_content = await file_obj.download_as_bytearray()

    try:
        workbook = openpyxl.load_workbook(io.BytesIO(file_content))
        sheet = workbook.active

        updates = {}
        count_nama = 0
        count_variasi = 0

        for row in sheet.iter_rows(min_row=2, values_only=True): # Mulai dari baris kedua
            if not row or not row[0]: continue

            nama_lengkap = str(row[0]).strip()
            variations_str = str(row[1] or "").strip()

            if not nama_lengkap: continue

            updates[normalize_name_key(nama_lengkap)] = nama_lengkap
            count_nama += 1

            if variations_str:
                variations = [v.strip() for v in variations_str.split(',') if v.strip()]
                for v in variations:
                    updates[normalize_name_key(v)] = nama_lengkap
                    count_variasi += 1

        if updates:
            db.reference('nama_master').update(updates)
            await update.message.reply_text(f"✅ Berhasil! {count_nama} nama lengkap dan {count_variasi} variasi telah diimpor ke database.")
        else:
            await update.message.reply_text("Tidak ada data valid yang ditemukan di dalam file.")

    except Exception as e:
        logger.error(f"Gagal memproses file Excel: {e}")
        await update.message.reply_text(f"Terjadi kesalahan saat memproses file Anda: {e}\n\nPastikan format file adalah .xlsx dan kolomnya benar (Kolom A: Nama Lengkap, Kolom B: Variasi).")

async def seed_names(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Perintah admin untuk mengisi database dengan daftar nama awal."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini.")
        return

    await update.message.reply_text("⏳ Menambahkan daftar nama awal ke database. Ini mungkin memerlukan beberapa saat...")

    nama_list = NAMA_AWAL_LIST

    try:
        ref_master = db.reference('nama_master')
        updates = {}
        for nama in nama_list:
            nama_bersih = nama.strip()
            if nama_bersih:
                updates[normalize_name_key(nama_bersih)] = nama_bersih
                nama_parts = nama_bersih.split(' ')
                if len(nama_parts) > 1:
                    nama_depan = nama_parts[0]
                    updates[normalize_name_key(nama_depan)] = nama_bersih

        logger.info(f"Akan menyimpan {len(updates)} data nama ke Firebase...")
        ref_master.update(updates)

        await update.message.reply_text(f"✅ Berhasil! {len(nama_list)} nama telah ditambahkan/diperbarui di database beserta variasinya.")
        logger.info(f"Admin {user_id} berhasil mengisi {len(nama_list)} nama ke database.")
    except Exception as e:
        logger.error(f"Gagal mengisi nama awal. Detail Galat: {e}", exc_info=True)
        await update.message.reply_text(f"Terjadi kesalahan saat menyimpan nama ke database. Silakan periksa log untuk detail teknis.\n\nGalat: `{e}`")

async def check_names(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Membandingkan nama di database dengan daftar nama awal di kode."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini.")
        return

    await update.message.reply_text("🔎 Membandingkan nama di database dengan daftar nama di kode...")

    try:
        # 1. Ambil nama dari database
        ref_master = db.reference('nama_master')
        nama_master_data = ref_master.get() or {}
        db_names_set = set(nama_master_data.values())

        # 2. Ambil nama dari daftar di kode
        new_names_set = set(NAMA_AWAL_LIST)

        # 3. Lakukan perbandingan
        sesuai = db_names_set.intersection(new_names_set)
        hanya_di_db = db_names_set - new_names_set
        hanya_di_daftar_baru = new_names_set - db_names_set

        # 4. Format pesan
        pesan = f"🔬 *Hasil Perbandingan Nama*\n\n"
        pesan += f"✅ *Sesuai ({len(sesuai)} nama)*\nNama-nama ini ada di daftar baru dan juga sudah ada di database.\n\n"

        if hanya_di_db:
            pesan += f"⚠️ *Hanya Ada di Database ({len(hanya_di_db)} nama)*\nNama-nama ini ada di database, tapi tidak ada di daftar baru. Mungkin perlu dihapus atau diperiksa:\n"
            for i, nama in enumerate(sorted(list(hanya_di_db)), 1):
                pesan += f"`{i}. {nama}`\n"
            pesan += "\n"

        if hanya_di_daftar_baru:
            pesan += f"🆕 *Hanya Ada di Daftar Baru ({len(hanya_di_daftar_baru)} nama)*\nNama-nama ini ada di daftar baru, tapi belum terdaftar di database. Jalankan `/seednames` untuk menambahkan:\n"
            for i, nama in enumerate(sorted(list(hanya_di_daftar_baru)), 1):
                pesan += f"`{i}. {nama}`\n"
            pesan += "\n"

        if not hanya_di_db and not hanya_di_daftar_baru:
                pesan += "🎉 Semua nama di database sudah sesuai dengan daftar nama di kode!"

        if len(pesan) > 4096:
            await update.message.reply_text("Hasil perbandingan terlalu panjang, akan dikirim sebagai file.")
            file_content = pesan.replace("*", "").replace("`", "")
            file_stream = io.BytesIO(file_content.encode('utf-8'))
            file_stream.seek(0)
            await context.bot.send_document(
                chat_id=update.effective_chat.id,
                document=file_stream,
                filename="hasil_cek_nama.txt"
            )
        else:
            await update.message.reply_markdown(pesan)

    except Exception as e:
        logger.error(f"Gagal memeriksa nama: {e}", exc_info=True)
        await update.message.reply_text(f"Terjadi kesalahan saat memeriksa nama: `{e}`")

async def update_rekap_names(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """(Admin) Memperbarui nama di database rekap agar sesuai dengan nama master."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini.")
        return

    await update.message.reply_text("⏳ Memulai proses pembaruan nama di database rekap. Ini bisa memakan waktu cukup lama jika data banyak...")

    try:
        # 1. Ambil semua data master nama dan perizinan
        ref_master = db.reference('nama_master')
        nama_master_data = ref_master.get() or {}

        ref_perizinan = db.reference('perizinan')
        perizinan_data = ref_perizinan.get() or {}

        if not perizinan_data:
            await update.message.reply_text("✅ Tidak ada data perizinan untuk diperbarui.")
            return

        # 2. Siapkan batch update
        updates_to_apply = {}
        updated_count = 0

        # 3. Iterasi melalui setiap data perizinan
        for key, izin in perizinan_data.items():
            old_name = izin.get('nama_lengkap')
            if not old_name:
                continue

            # 4. Cari nama yang benar di master data
            normalized_old_name = normalize_name_key(old_name)
            correct_name = nama_master_data.get(normalized_old_name)

            # 5. Jika nama yang benar ditemukan dan berbeda dengan nama lama
            if correct_name and correct_name != old_name:
                # Tambahkan path update ke batch
                updates_to_apply[f'{key}/nama_lengkap'] = correct_name
                updated_count += 1

        # 6. Terapkan pembaruan jika ada
        if updates_to_apply:
            logger.info(f"Akan memperbarui {updated_count} data nama di rekap...")
            ref_perizinan.update(updates_to_apply)
            await update.message.reply_text(f"✅ Berhasil! {updated_count} data nama di rekap telah diperbarui agar sesuai dengan daftar nama master.")
        else:
            await update.message.reply_text("✅ Semua nama di database rekap sudah sesuai. Tidak ada yang perlu diperbarui.")

    except Exception as e:
        logger.error(f"Gagal memperbarui nama rekap: {e}", exc_info=True)
        await update.message.reply_text(f"Terjadi kesalahan saat memperbarui nama di rekap: `{e}`")

async def sesuaikannama(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """(Admin) Menghapus semua nama di DB dan menggantinya dengan daftar nama baru dari kode."""
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini.")
        return

    await update.message.reply_text("‼️ *PERINGATAN:* Perintah ini akan MENGHAPUS SEMUA nama yang ada di database dan menggantinya dengan daftar baru. Proses ini tidak bisa dibatalkan.\n\n⏳ Memulai proses...", parse_mode='Markdown')

    nama_list = NAMA_AWAL_LIST

    try:
        ref_master = db.reference('nama_master')

        # 1. Hapus semua data yang ada di node 'nama_master'
        ref_master.delete()
        logger.info("Database nama_master lama telah dihapus.")

        # 2. Buat data baru dari daftar NAMA_AWAL_LIST
        updates = {}
        for nama in nama_list:
            nama_bersih = nama.strip()
            if nama_bersih:
                updates[normalize_name_key(nama_bersih)] = nama_bersih
                nama_parts = nama_bersih.split(' ')
                if len(nama_parts) > 1:
                    nama_depan = nama_parts[0]
                    updates[normalize_name_key(nama_depan)] = nama_bersih

        # 3. Simpan data baru ke database
        logger.info(f"Akan menyimpan {len(updates)} data nama baru ke Firebase...")
        ref_master.set(updates) # Menggunakan .set() untuk menulis data baru setelah penghapusan

        await update.message.reply_text(f"✅ Berhasil! Database nama telah disesuaikan. {len(nama_list)} nama baru telah disimpan.")
        logger.info(f"Admin {user_id} berhasil menyesuaikan database nama.")
    except Exception as e:
        logger.error(f"Gagal menyesuaikan nama. Detail Galat: {e}", exc_info=True)
        await update.message.reply_text(f"Terjadi kesalahan saat menyesuaikan nama. Silakan periksa log untuk detail teknis.\n\nGalat: `{e}`")

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani semua pesan teks untuk perizinan, termasuk beberapa izin dalam satu pesan."""
    message = update.message
    original_user = message.forward_from or message.from_user

    if not original_user:
        await update.message.reply_text("Tidak bisa merekap izin dari pengguna dengan pengaturan privasi aktif.")
        return

    message_text = message.text.strip()
    
    # Improved Regex to better handle separation and prevent capturing empty details
    permission_blocks = re.findall(r'([IKD])\s*/\s*(.*?)(?=\s*\b[IKD][\s/]|Z$|$)', message_text + "Z", re.IGNORECASE | re.DOTALL)

    if not permission_blocks:
        return

    saved_confirmations = []
    duplicate_confirmations = []
    error_confirmations = []

    ref_master_nama = db.reference('nama_master')
    nama_master_data = ref_master_nama.get() or {}
    all_full_names = list(set(nama_master_data.values()))

    timestamp_utc = datetime.utcnow().isoformat() + "Z"
    user_info = {
        'telegram_user_id': original_user.id,
        'telegram_username': original_user.username or "tidak_ada",
        'timestamp': timestamp_utc,
    }
    if message.forward_from:
        user_info['forwarded_by_user_id'] = message.from_user.id
        user_info['forwarded_by_username'] = message.from_user.username or "tidak_ada"

    ref_perizinan = db.reference('perizinan')

    for kode_izin_raw, detail_izin_raw in permission_blocks:
        kode_izin = kode_izin_raw.upper()
        parts = [p.strip() for p in detail_izin_raw.strip().split('/') if p.strip()]

        if not parts:
            continue

        parsed_tanggal = None
        parsed_sholat = set()

        # --- Proses Tanggal ---
        unprocessed_parts_after_date = []
        for part in parts:
            if re.fullmatch(r'\d{8}', part) and not parsed_tanggal:
                try:
                    parsed_tanggal = datetime.strptime(part, '%d%m%Y').strftime('%d-%m-%Y')
                except ValueError:
                    unprocessed_parts_after_date.append(part)
            else:
                unprocessed_parts_after_date.append(part)

        if not parsed_tanggal:
            parsed_tanggal = datetime.now(ZoneInfo("Asia/Jakarta")).strftime('%d-%m-%Y')

        # --- Proses Sholat (hanya untuk Izin 'I') ---
        unprocessed_parts_after_sholat = []
        if kode_izin == 'I':
            for part in unprocessed_parts_after_date:
                potential_sholats = re.split(r'[\s,.-]+|dan|&', part)
                is_purely_sholat_part = True
                sholats_in_part = {normalize_sholat(s) for s in potential_sholats if normalize_sholat(s)}
                if not sholats_in_part:
                    is_purely_sholat_part = False
                else:
                    for s in potential_sholats:
                        if s and not normalize_sholat(s):
                            is_purely_sholat_part = False
                            break
                if is_purely_sholat_part:
                    parsed_sholat.update(sholats_in_part)
                else:
                    unprocessed_parts_after_sholat.append(part)
        else:
            unprocessed_parts_after_sholat = unprocessed_parts_after_date

        # --- Proses Nama dan Alasan dengan Logika Baru ---
        parsed_nama_final = set()
        unprocessed_parts_for_reason = []
        ambiguous_errors = []

        for part in unprocessed_parts_after_sholat:
            potential_names = [name.strip() for name in re.split(r'\s*&\s*|\s+dan\s+|\s*,\s*', part) if name.strip()]
            resolved_names_in_part = []
            is_a_name_part = True

            for p_name in potential_names:
                status, result = resolve_name(p_name, nama_master_data, all_full_names)
                if status == 'SUCCESS':
                    resolved_names_in_part.append(result)
                elif status == 'AMBIGUOUS':
                    ambiguous_errors.append(f"Nama '{p_name}' ambigu, bisa merujuk ke: {', '.join(result)}")
                    is_a_name_part = False
                    break
                else: # NOT_FOUND
                    is_a_name_part = False
                    break
            
            if is_a_name_part:
                parsed_nama_final.update(resolved_names_in_part)
            else:
                unprocessed_parts_for_reason.append(part)

        if ambiguous_errors:
            error_confirmations.extend(ambiguous_errors)
            continue

        parsed_alasan = " ".join(unprocessed_parts_for_reason)

        # --- Validasi Hasil Parsing ---
        if not parsed_nama_final:
            error_confirmations.append(f"Gagal: `{kode_izin_raw}/{detail_izin_raw}` (Nama tidak ditemukan/dikenali)")
            continue
        if not parsed_alasan:
            error_confirmations.append(f"Gagal: `{kode_izin_raw}/{detail_izin_raw}` (Alasan tidak ditemukan)")
            continue
        if kode_izin == 'I' and not parsed_sholat:
            error_confirmations.append(f"Gagal: `{kode_izin_raw}/{detail_izin_raw}` (Sholat tidak ditemukan)")
            continue

        # --- Simpan ke Database ---
        nama_list = list(parsed_nama_final)
        for nama in nama_list:
            base_data = {
                'nama_lengkap': nama,
                'alasan': parsed_alasan,
                'tanggal_izin': parsed_tanggal,
                'teks_asli': message_text,
                **user_info
            }
            if kode_izin == 'I':
                for sholat in parsed_sholat:
                    data_to_save = {**base_data, 'tipe_izin': 'Sholat Jama\'ah', 'sholat_terizin': sholat}
                    existing_data = ref_perizinan.order_by_child('tanggal_izin').equal_to(parsed_tanggal).get()
                    is_duplicate = any(
                        (izin.get('nama_lengkap', '').lower() == nama.lower() and
                         izin.get('tipe_izin') == 'Sholat Jama\'ah' and
                         izin.get('sholat_terizin', '').lower() == sholat.lower())
                        for izin in (existing_data or {}).values()
                    )
                    if is_duplicate:
                        duplicate_confirmations.append(f"{nama} (Sholat {sholat})")
                    else:
                        ref_perizinan.push(data_to_save)
                        saved_confirmations.append(f"{nama} (Sholat {sholat})")

            elif kode_izin in ['D', 'K']:
                tipe_izin_str = 'Keluar Area' if kode_izin == 'D' else 'Kegiatan'
                data_to_save = {**base_data, 'tipe_izin': tipe_izin_str}
                existing_data = ref_perizinan.order_by_child('tanggal_izin').equal_to(parsed_tanggal).get()
                is_duplicate = any(
                    (izin.get('nama_lengkap', '').lower() == nama.lower() and izin.get('tipe_izin') == tipe_izin_str)
                    for izin in (existing_data or {}).values()
                )
                if is_duplicate:
                    duplicate_confirmations.append(f"{nama} ({tipe_izin_str})")
                else:
                    ref_perizinan.push(data_to_save)
                    saved_confirmations.append(f"{nama} ({tipe_izin_str})")

    final_message = ""
    if saved_confirmations:
        final_message += f"✅ *Izin Berhasil Dicatat*\n- " + "\n- ".join(saved_confirmations)
    if duplicate_confirmations:
        final_message += f"\n\n⚠️ *Izin Berikut Tidak Dicatat (Data Ganda)*\n- " + "\n- ".join(duplicate_confirmations)
    if error_confirmations:
        final_message += f"\n\n❌ *Izin Berikut Gagal Diproses*\n- " + "\n- ".join(error_confirmations)

    if final_message:
        await update.message.reply_markdown(final_message)


# --- FUNGSI REKAP DAN LAINNYA ---

async def rekap(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini.")
        return
    keyboard = [
        [InlineKeyboardButton("📅 Harian", callback_data="rekap_harian")],
        [InlineKeyboardButton("🗓️ Bulanan", callback_data="rekap_bulanan")],
        [InlineKeyboardButton("🗂️ Keseluruhan", callback_data="rekap_keseluruhan")],
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    await update.message.reply_text("Silakan pilih jenis rekap yang diinginkan:", reply_markup=reply_markup)

async def rekap_menu_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    choice = query.data
    if choice == "rekap_harian": await tampilkan_pilihan_harian(query)
    elif choice == "rekap_bulanan": await tampilkan_pilihan_bulanan(query)
    elif choice == "rekap_keseluruhan": await tampilkan_rekap_keseluruhan(query, context)

async def tampilkan_pilihan_harian(query):
    await query.edit_message_text("🔎 Mengambil daftar tanggal, mohon tunggu...")
    try:
        ref = db.reference('perizinan')
        data = ref.get()
        if not data: await query.edit_message_text("✅ Belum ada data perizinan sama sekali."); return
        all_dates = [izin.get('tanggal_izin') for izin in data.values() if izin.get('tanggal_izin')]
        unique_dates = sorted(list(set(all_dates)), key=lambda d: datetime.strptime(d, '%d-%m-%Y'), reverse=True)
        if not unique_dates: await query.edit_message_text("✅ Tidak ada data dengan format tanggal yang valid."); return
        keyboard = [[InlineKeyboardButton(date_str, callback_data=f"rekap_tgl_{date_str}")] for date_str in unique_dates]
        await query.edit_message_text("Pilih tanggal rekap harian:", reply_markup=InlineKeyboardMarkup(keyboard))
    except Exception as e:
        logger.error(f"Gagal mengambil daftar tanggal: {e}"); await query.edit_message_text("Maaf, terjadi kesalahan.")

async def tampilkan_pilihan_bulanan(query):
    await query.edit_message_text("🔎 Mengambil daftar bulan, mohon tunggu...")
    try:
        ref = db.reference('perizinan')
        data = ref.get()
        if not data: await query.edit_message_text("✅ Belum ada data perizinan sama sekali."); return
        months = {datetime.strptime(tgl, '%d-%m-%Y').strftime('%m-%Y') for izin in data.values() if (tgl := izin.get('tanggal_izin'))}
        sorted_months = sorted(list(months), key=lambda m: datetime.strptime(m, '%m-%Y'), reverse=True)
        if not sorted_months: await query.edit_message_text("✅ Tidak ada data dengan format tanggal yang valid."); return
        keyboard = [[InlineKeyboardButton(datetime.strptime(m, '%m-%Y').strftime('%B %Y'), callback_data=f"rekap_bln_{m}")] for m in sorted_months]
        await query.edit_message_text("Pilih bulan rekap:", reply_markup=InlineKeyboardMarkup(keyboard))
    except Exception as e:
        logger.error(f"Gagal mengambil daftar bulan: {e}"); await query.edit_message_text("Maaf, terjadi kesalahan.")

def get_local_time(ts):
    if not ts: return ""
    try: return (datetime.fromisoformat(ts.replace('Z', '+00:00')) + timedelta(hours=7)).strftime('%H:%M')
    except: return ""

def format_single_day_rekap(data_harian):
    """Memformat rekap untuk satu hari, dikelompokkan berdasarkan nama."""
    if not data_harian:
        return "_Tidak ada data._\n"

    grouped_by_name = defaultdict(list)
    for izin in data_harian:
        grouped_by_name[izin.get('nama_lengkap', 'N/A')].append(izin)

    sorted_names = sorted(grouped_by_name.keys())
    pesan = ""
    for i, nama in enumerate(sorted_names, 1):
        pesan += f"*{i}. {nama}*\n"
        permissions_for_name = grouped_by_name[nama]

        # Group permissions by their original text to avoid repetition
        grouped_by_original_text = defaultdict(list)
        for p in permissions_for_name:
            original_text = p.get('teks_asli', 'Teks asli tidak tersimpan')
            grouped_by_original_text[original_text].append(p)

        for original_text, permissions in grouped_by_original_text.items():
            # Display the parsed details first
            for izin in permissions:
                waktu = get_local_time(izin.get('timestamp'))
                tipe = izin.get('tipe_izin')
                alasan = izin.get('alasan', 'N/A')
                if tipe == 'Sholat Jama\'ah':
                    sholat = izin.get('sholat_terizin', 'N/A')
                    pesan += f"   - Izin Sholat: {sholat} ({alasan}) {waktu}\n"
                elif tipe == 'Keluar Area':
                    pesan += f"   - Keluar Area: {alasan} {waktu}\n"
                elif tipe == 'Kegiatan':
                    pesan += f"   - Kegiatan: {alasan} {waktu}\n"
            # Then, display the original text that generated these permissions
            pesan += f"     `Pesan Asli: {original_text}`\n"

    return pesan

async def rekap_tanggal_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    tanggal_rekap_str = query.data.split('_', 2)[-1]
    await query.edit_message_text(text=f"🔎 Memformat data untuk tanggal {tanggal_rekap_str}...")
    ref = db.reference('perizinan')
    all_data = ref.order_by_child('tanggal_izin').equal_to(tanggal_rekap_str).get()
    if not all_data: await query.edit_message_text(f"✅ Tidak ada data untuk tanggal {tanggal_rekap_str}."); return
    dt_object = datetime.strptime(tanggal_rekap_str, '%d-%m-%Y')
    title = f"📄 *Rekap Perizinan*\n_{dt_object.strftime('%A, %d %B %Y')}_"
    pesan_rekap = f"{title}\n\n{format_single_day_rekap(all_data.values())}\nTotal: *{len(all_data)}* perizinan."
    keyboard = [[InlineKeyboardButton("📁 Ekspor ke XLSX", callback_data=f"export_xlsx_tgl_{tanggal_rekap_str}")]]
    await query.edit_message_text(pesan_rekap, parse_mode='Markdown', reply_markup=InlineKeyboardMarkup(keyboard))

async def rekap_bulan_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    month_year_str = query.data.split('_', 2)[-1]
    dt_month = datetime.strptime(month_year_str, '%m-%Y')
    label = dt_month.strftime('%B %Y')
    await query.edit_message_text(text=f"🔎 Mengambil data untuk bulan {label}...")
    ref = db.reference('perizinan')
    all_data = ref.get() or {}
    data_bulan = [izin for izin in all_data.values() if izin.get('tanggal_izin') and izin.get('tanggal_izin').endswith(month_year_str)]
    if not data_bulan: await query.edit_message_text(f"✅ Tidak ada data untuk bulan {label}."); return
    grouped_by_date = defaultdict(list)
    for izin in data_bulan: grouped_by_date[izin['tanggal_izin']].append(izin)
    pesan_rekap = f"📄 *Rekap Perizinan Bulan {label}*\n\n"
    sorted_dates = sorted(grouped_by_date.keys(), key=lambda d: datetime.strptime(d, '%d-%m-%Y'))
    for date_str in sorted_dates:
        dt_object = datetime.strptime(date_str, '%d-%m-%Y')
        pesan_rekap += f"--- *{dt_object.strftime('%A, %d %B %Y')}* ---\n{format_single_day_rekap(grouped_by_date[date_str])}\n\n"
    pesan_rekap += f"Total Keseluruhan Bulan Ini: *{len(data_bulan)}* perizinan."
    keyboard = [[InlineKeyboardButton(f"📁 Ekspor Bulan {label} ke XLSX", callback_data=f"export_xlsx_bln_{month_year_str}")]]
    if len(pesan_rekap) > 4096: await query.edit_message_text(f"Data untuk bulan {label} terlalu panjang. Silakan ekspor.", reply_markup=InlineKeyboardMarkup(keyboard))
    else: await query.edit_message_text(pesan_rekap, parse_mode='Markdown', reply_markup=InlineKeyboardMarkup(keyboard))

async def tampilkan_rekap_keseluruhan(query, context):
    await query.edit_message_text("🔎 Mengambil semua data, ini mungkin perlu waktu...")
    ref = db.reference('perizinan')
    all_data = ref.get() or {}
    if not all_data: await query.edit_message_text("✅ Belum ada data perizinan sama sekali."); return
    grouped_data = defaultdict(lambda: defaultdict(list))
    for izin in all_data.values():
        if tgl_str := izin.get('tanggal_izin'):
            try:
                dt = datetime.strptime(tgl_str, '%d-%m-%Y')
                grouped_data[dt.strftime('%Y-%m')][tgl_str].append(izin)
            except ValueError: continue
    pesan_rekap = "📄 *Rekap Perizinan Keseluruhan*\n\n"
    for month_key in sorted(grouped_data.keys(), reverse=True):
        pesan_rekap += f"==============\n*Bulan {datetime.strptime(month_key, '%Y-%m').strftime('%B %Y')}*\n==============\n\n"
        daily_data_in_month = grouped_data[month_key]
        for date_str in sorted(daily_data_in_month.keys(), key=lambda d: datetime.strptime(d, '%d-%m-%Y')):
            pesan_rekap += f"--- *{datetime.strptime(date_str, '%d-%m-%Y').strftime('%A, %d')}* ---\n{format_single_day_rekap(daily_data_in_month[date_str])}\n\n"
    pesan_rekap += f"Total Keseluruhan: *{len(all_data)}* perizinan."
    keyboard = [[InlineKeyboardButton("📁 Ekspor Semua Data ke XLSX", callback_data="export_xlsx_all")]]
    if len(pesan_rekap) > 4096: await query.edit_message_text("Data keseluruhan terlalu panjang. Silakan ekspor.", reply_markup=InlineKeyboardMarkup(keyboard))
    else: await query.edit_message_text(pesan_rekap, parse_mode='Markdown', reply_markup=InlineKeyboardMarkup(keyboard))

async def export_xlsx_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer("Sedang memproses file Excel...")
    callback_data = query.data
    parts = callback_data.split('_')
    export_type, identifier = parts[2], (parts[3] if len(parts) > 3 else None)
    ref, data_to_export, nama_file = db.reference('perizinan'), {}, "rekap_izin.xlsx"
    if export_type == "tgl":
        data_to_export = ref.order_by_child('tanggal_izin').equal_to(identifier).get()
        nama_file = f"rekap_izin_{identifier}.xlsx"
    elif export_type in ["bln", "all"]:
        all_data = ref.get() or {}
        if export_type == "bln":
            data_to_export = {k: v for k, v in all_data.items() if v.get('tanggal_izin', '').endswith(identifier)}
            nama_file = f"rekap_izin_{identifier.replace('-', '_')}.xlsx"
        else:
            data_to_export = all_data
            nama_file = "rekap_izin_keseluruhan.xlsx"
    if not data_to_export: await query.edit_message_text("Tidak ada data untuk diekspor."); return
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Rekap Perizinan"
    # Menambahkan header kolom baru
    sheet.append(["No", "Tanggal Izin", "Nama Lengkap", "Tipe Izin", "Alasan", "Sholat Terizin", "Username Telegram", "Waktu Izin (WIB)", "Teks Izin Asli"])
    
    # Sort data by date before writing to excel
    sorted_data = sorted(data_to_export.items(), key=lambda item: datetime.strptime(item[1].get('tanggal_izin', '01-01-1970'), '%d-%m-%Y'))

    for i, (key, izin) in enumerate(sorted_data, 1):
        waktu_wib = ''
        if ts := izin.get('timestamp'):
            try: waktu_wib = (datetime.fromisoformat(ts.replace('Z', '+00:00')) + timedelta(hours=7)).strftime('%d-%m-%Y %H:%M:%S')
            except ValueError: waktu_wib = ts
        # Menambahkan data untuk kolom baru
        sheet.append([
            i,
            izin.get('tanggal_izin', ''),
            izin.get('nama_lengkap', ''),
            izin.get('tipe_izin', ''),
            izin.get('alasan', ''),
            izin.get('sholat_terizin', '-'),
            izin.get('telegram_username', ''),
            waktu_wib,
            izin.get('teks_asli', '') # Mengambil data teks asli
        ])
    file_stream = io.BytesIO()
    workbook.save(file_stream)
    file_stream.seek(0)
    await context.bot.send_document(chat_id=query.message.chat_id, document=file_stream, filename=nama_file)
    await query.edit_message_reply_markup(reply_markup=None)
    await query.message.reply_text(f"✅ File Excel *{nama_file}* telah dikirim.", parse_mode='Markdown')

async def hapus(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    if user_id not in ADMIN_IDS:
        await update.message.reply_text("⛔ Maaf, hanya admin yang dapat menggunakan perintah ini."); return
    try:
        tanggal_hapus_input = context.args[0]
        tanggal_db_format = datetime.strptime(tanggal_hapus_input, '%d%m%Y').strftime('%d-%m-%Y')
    except (IndexError, ValueError):
        await update.message.reply_text("Format salah. Gunakan: `/hapus DDMMYYYY`, contoh: `/hapus 17082024`"); return

    await update.message.reply_text(f"⏳ Mencari data untuk tanggal {tanggal_db_format}...")
    try:
        ref = db.reference('perizinan')
        data_to_delete = ref.order_by_child('tanggal_izin').equal_to(tanggal_db_format).get()
        if not data_to_delete:
            await update.message.reply_text(f"✅ Tidak ada data untuk tanggal {tanggal_db_format}."); return

        for key in data_to_delete:
            ref.child(key).delete()

        await update.message.reply_text(f"🗑️ Berhasil! *{len(data_to_delete)}* data untuk tanggal *{tanggal_db_format}* telah dihapus.", parse_mode='Markdown')
    except Exception as e:
        logger.error(f"Gagal menghapus data: {e}")
        await update.message.reply_text("Maaf, terjadi kesalahan saat menghapus data.")

def main_bot():
    """Main function to set up and run the bot."""
    application = Application.builder().token(TELEGRAM_TOKEN).build()
    
    # Menambahkan semua handler
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("daftarkan", daftarkan))
    application.add_handler(CommandHandler("uploadnama", upload_nama_command))
    application.add_handler(CommandHandler("seednames", seed_names))
    application.add_handler(CommandHandler("ceknama", check_names))
    application.add_handler(CommandHandler("updatenames", update_rekap_names))
    application.add_handler(CommandHandler("sesuaikannama", sesuaikannama))
    application.add_handler(CommandHandler("rekap", rekap))
    application.add_handler(CommandHandler("hapus", hapus))
    
    # Callback Query Handlers
    application.add_handler(CallbackQueryHandler(rekap_menu_callback, pattern=r'^rekap_(harian|bulanan|keseluruhan)$'))
    application.add_handler(CallbackQueryHandler(rekap_tanggal_callback, pattern=r'^rekap_tgl_'))
    application.add_handler(CallbackQueryHandler(rekap_bulan_callback, pattern=r'^rekap_bln_'))
    application.add_handler(CallbackQueryHandler(export_xlsx_callback, pattern=r'^export_xlsx_'))
    
    # Message Handlers
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    application.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    
    logger.info("Bot is starting to poll...")
    application.run_polling()

if __name__ == "__main__":
    start_server_thread()
    main_bot()