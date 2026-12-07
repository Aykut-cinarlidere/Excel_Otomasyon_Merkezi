from __future__ import annotations

import os
import re
from datetime import datetime, time, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from tkcalendar import DateEntry

from base_module import BaseExcelModule

ZIYARET_DOLGU = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
UZUN_SURE_DOLGU = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")  # 20 dk üzeri hücre dolgusu
NORMAL_YAZI = Font(name="Calibri", size=11, color="000000")
UZUN_SURE_YAZI = Font(name="Calibri", size=11, color="000000", bold=True)  # 20 dk üzeri siyah yazı


def sureyi_dakikaya_cevir(deger) -> float | None:
    """Süre hücresindeki değeri dakika cinsinden float'a çevirir."""
    if deger is None or deger == "":
        return None

    if isinstance(deger, timedelta):
        return deger.total_seconds() / 60.0

    if isinstance(deger, time):
        return deger.hour * 60.0 + deger.minute + deger.second / 60.0

    if isinstance(deger, datetime):
        return deger.hour * 60.0 + deger.minute + deger.second / 60.0

    if isinstance(deger, (int, float)):
        # Excel'de gün kesri olarak tutulmuş süre (ör. 0.02 gün ~ 28.8 dk) ise kontrol et
        if 0 < deger < 1:
            return float(deger) * 24.0 * 60.0
        return float(deger)

    metin = str(deger).strip().replace(",", ".")

    # "HH:MM:SS" veya "MM:SS" formatı
    if ":" in metin:
        parcalar = metin.split(":")
        try:
            sayilar = [float(p) for p in parcalar]
            if len(sayilar) == 3:
                saat, dk, sn = sayilar
                return saat * 60.0 + dk + sn / 60.0
            if len(sayilar) == 2:
                dk, sn = sayilar
                return dk + sn / 60.0
        except ValueError:
            return None

    # "25 dk", "25.5 dakika", "1 sa 15 dk" gibi ifadeler
    saat_eslesme = re.search(r"(\d+(?:\.\d+)?)\s*(?:sa|saat|h)", metin, re.IGNORECASE)
    dk_eslesme = re.search(r"(\d+(?:\.\d+)?)\s*(?:dk|dakika|m)", metin, re.IGNORECASE)
    if saat_eslesme or dk_eslesme:
        toplam = 0.0
        if saat_eslesme:
            toplam += float(saat_eslesme.group(1)) * 60.0
        if dk_eslesme:
            toplam += float(dk_eslesme.group(1))
        return toplam

    try:
        return float(metin)
    except ValueError:
        return None


# Girdi dosyasındaki B1:U1 arası beklenen tam başlık sırası (stil doğrulaması)
EXPECTED_SOURCE_HEADERS = [
    "Bölge Kodu",
    "Bölge Adı",
    "Rut Kodu",
    "Rut Adı",
    "TTBos Kodu",
    "Kullanıcı Adı",
    "Araç Plaka",
    "Müşteri Kodu",
    "Müşteri Tabela Adı",
    "Müşteri Adı",
    "Plan Sırası",
    "Ziyaret Sırası",
    "Ziyaret Başlangıç Saati",
    "Ziyaret Bitiş Saati",
    "Ziyaret Süresi",
    "Ziyaret Durum Bilgisi",
    "Chek In Mesafe",
    "Chek Out Mesafe",
    "Fiziki Ziyaret Sayısı",
    "Ortalama Fiziki Ziyaret Süresi",
]

# Çıktıda kalacak 13 sütun (girdi dosyasındaki orijinal adlarıyla eşleşmek için)
TARGET_SOURCE_COLUMNS = [
    "Araç Plaka",
    "Müşteri Kodu",
    "Müşteri Adı",
    "Plan Sırası",
    "Ziyaret Sırası",
    "Ziyaret Başlangıç Saati",
    "Ziyaret Bitiş Saati",
    "Ziyaret Süresi",
    "Ziyaret Durum Bilgisi",
    "Chek In Mesafe",
    "Chek Out Mesafe",
    "Fiziki Ziyaret Sayısı",
    "Ortalama Fiziki Ziyaret Süresi",
]

# Çıktı tablosunda görünecek sütun başlıkları
OUTPUT_HEADERS = [
    "Araç Plaka",
    "Müşteri Kodu",
    "Müşteri Adı",
    "Plan Sırası",
    "Ziyaret Sırası",
    "Ziyaret Başlangıç Saati",
    "Ziyaret Bitiş Saati",
    "Ziyaret Süresi",
    "Ziyaret Durum Bilgisi",
    "Chek In Mesafe",
    "Chek Out Mesafe",
    "Fiziki Ziyaret",
    "Ort. Ziyaret",
]

DEFAULT_OUTPUT_DIR = Path(r"C:\Users\user\Desktop\REPORTS\TTROTAM\CORE")


class TtrotamDetayModule(BaseExcelModule):
    name = "TTROTAM RAPOR"
    description = "Detay Raporu sayfalarını doğrular, biçimlendirir ve Kullanıcı Adı sekmeleriyle tek dosyada toplar."

    def __init__(self) -> None:
        self.selected_files: list[Path] = []
        self.output_dir: Path = DEFAULT_OUTPUT_DIR
        self.log = lambda msg: None

    def build_ui(self, parent: ctk.CTkFrame, log_callback) -> None:
        self.log = log_callback

        # Üst Bilgi Kartı
        header_frame = ctk.CTkFrame(parent, corner_radius=10)
        header_frame.pack(fill="x", padx=16, pady=(12, 8))

        ctk.CTkLabel(
            header_frame,
            text=self.name,
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(8, 2))

        ctk.CTkLabel(
            header_frame,
            text=self.description,
            font=ctk.CTkFont(size=12),
            text_color="#9CA3AF",
        ).pack(anchor="w", padx=14, pady=(0, 8))

        # Ayarlar ve Tarih Seçimi Kartı
        settings_frame = ctk.CTkFrame(parent, corner_radius=10)
        settings_frame.pack(fill="x", padx=16, pady=4)

        row1 = ctk.CTkFrame(settings_frame, fg_color="transparent")
        row1.pack(fill="x", padx=14, pady=(10, 4))

        ctk.CTkLabel(row1, text="Rapor Tarihi:", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")

        self.date_entry = DateEntry(
            row1,
            width=14,
            background="#1F2937",
            foreground="white",
            borderwidth=1,
            date_pattern="dd.mm.yyyy",
            locale="tr_TR",
        )
        self.date_entry.pack(side="left", padx=(10, 20))
        self.date_entry.bind("<<DateEntrySelected>>", lambda _: self._update_preview_label())

        self.preview_label = ctk.CTkLabel(
            row1,
            text="",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#38BDF8",
        )
        self.preview_label.pack(side="left")

        # Kayıt Klasörü Satırı
        row2 = ctk.CTkFrame(settings_frame, fg_color="transparent")
        row2.pack(fill="x", padx=14, pady=(4, 10))

        ctk.CTkLabel(row2, text="Kayıt Klasörü:", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")

        self.dir_label = ctk.CTkLabel(
            row2,
            text=str(self.output_dir),
            font=ctk.CTkFont(size=12),
            text_color="#D1D5DB",
        )
        self.dir_label.pack(side="left", padx=10)

        ctk.CTkButton(
            row2,
            text="Değiştir",
            width=90,
            height=28,
            fg_color="#374151",
            hover_color="#4B5563",
            command=self._choose_output_dir,
        ).pack(side="right")

        # Alt İşlem Butonu (Önce sabitlenir ki pencere küçülse dahi kaybolmasın)
        action_frame = ctk.CTkFrame(parent, fg_color="transparent")
        action_frame.pack(side="bottom", fill="x", padx=16, pady=(6, 12))

        ctk.CTkButton(
            action_frame,
            text="Raporu Oluştur ve Kaydet",
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#10B981",
            hover_color="#059669",
            text_color="#06281E",
            command=self._run_process,
        ).pack(fill="x")

        # Dosya Seçim ve Liste Alanı
        files_frame = ctk.CTkFrame(parent, corner_radius=10)
        files_frame.pack(fill="both", expand=True, padx=16, pady=4)

        btn_bar = ctk.CTkFrame(files_frame, fg_color="transparent")
        btn_bar.pack(fill="x", padx=14, pady=(10, 6))

        ctk.CTkButton(
            btn_bar,
            text="+ Excel Dosyaları Seç",
            width=170,
            height=32,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._select_files,
        ).pack(side="left")

        ctk.CTkButton(
            btn_bar,
            text="Listeyi Temizle",
            width=120,
            height=32,
            fg_color="#374151",
            hover_color="#4B5563",
            command=self._clear_files,
        ).pack(side="left", padx=10)

        self.count_label = ctk.CTkLabel(btn_bar, text="Seçili dosya: 0", font=ctk.CTkFont(size=12))
        self.count_label.pack(side="right")

        self.file_listbox = ctk.CTkTextbox(files_frame, height=90, font=ctk.CTkFont(size=12))
        self.file_listbox.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        self.file_listbox.configure(state="disabled")

        self._update_preview_label()

    def _update_preview_label(self) -> None:
        selected_date = self.date_entry.get_date()
        filename = f"{selected_date.strftime('%d.%m')} TTROTAM.xlsx"
        self.preview_label.configure(text=f"Çıktı Adı: {filename}")

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(initialdir=str(self.output_dir))
        if chosen:
            self.output_dir = Path(chosen)
            self.dir_label.configure(text=str(self.output_dir))

    def _select_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Excel Dosyalarını Seçin",
            filetypes=[("Excel Dosyaları", "*.xlsx *.xlsm")],
        )
        if not paths:
            return

        added = 0
        for p in paths:
            path_obj = Path(p)
            if path_obj not in self.selected_files:
                self.selected_files.append(path_obj)
                added += 1

        self._refresh_file_list()
        self.log(f"{added} yeni dosya listeye eklendi. Toplam: {len(self.selected_files)}")

    def _clear_files(self) -> None:
        self.selected_files.clear()
        self._refresh_file_list()
        self.log("Dosya listesi temizlendi.")

    def _refresh_file_list(self) -> None:
        self.file_listbox.configure(state="normal")
        self.file_listbox.delete("1.0", "end")
        for idx, f in enumerate(self.selected_files, start=1):
            self.file_listbox.insert("end", f"{idx}. {f.name}\n")
        self.file_listbox.configure(state="disabled")
        self.count_label.configure(text=f"Seçili dosya: {len(self.selected_files)}")

    @staticmethod
    def _sanitize_sheet_name(raw_name: str, existing_names: set[str]) -> str:
        cleaned = re.sub(r"[\\/*?:\[\]]", " ", str(raw_name)).strip()
        if not cleaned:
            cleaned = "Sayfa"
        base = cleaned[:31]
        candidate = base
        counter = 2
        while candidate.lower() in {n.lower() for n in existing_names}:
            suffix = f" ({counter})"
            candidate = f"{base[: 31 - len(suffix)]}{suffix}"
            counter += 1
        return candidate

    @staticmethod
    def _parse_sort_time(val) -> tuple[int, str]:
        if isinstance(val, datetime):
            return (val.hour * 3600 + val.minute * 60 + val.second, "")
        if isinstance(val, time):
            return (val.hour * 3600 + val.minute * 60 + val.second, "")
        text = str(val or "").strip()
        parts = text.split(":")
        if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
            h = int(parts[0])
            m = int(parts[1])
            s = int(parts[2]) if len(parts[2]) > 0 and parts[2].isdigit() else 0
            return (h * 3600 + m * 60 + s, text)
        return (999999, text)

    def _validate_and_extract(self, file_path: Path) -> tuple[str, list[list]]:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if "Detay Raporu" not in wb.sheetnames:
            raise ValueError(f"'{file_path.name}' dosyasında 'Detay Raporu' sekmesi bulunamadı.")

        ws = wb["Detay Raporu"]

        actual_headers = [
            str(ws.cell(row=1, column=col_idx).value or "").strip()
            for col_idx in range(2, 22)  # B (2) -> U (21)
        ]

        if actual_headers != EXPECTED_SOURCE_HEADERS:
            raise ValueError(
                f"'{file_path.name}' beklenen başlık şablonuna (B1:U1) uymuyor, reddedildi."
            )

        first_fill = ws.cell(row=1, column=2).fill
        if not first_fill or first_fill.fill_type is None:
            raise ValueError(f"'{file_path.name}' başlık satırı stili standart şablona uymuyor.")

        header_to_col = {name: idx + 2 for idx, name in enumerate(EXPECTED_SOURCE_HEADERS)}
        user_col_idx = header_to_col["Kullanıcı Adı"]
        start_time_target_idx = TARGET_SOURCE_COLUMNS.index("Ziyaret Başlangıç Saati")

        extracted_rows: list[list] = []
        sheet_owner_name = ""

        for row_idx in range(2, ws.max_row + 1):
            row_values_all = [ws.cell(row=row_idx, column=c).value for c in range(2, 22)]
            if all(v is None or str(v).strip() == "" for v in row_values_all):
                continue

            if not sheet_owner_name:
                raw_user = ws.cell(row=row_idx, column=user_col_idx).value
                if raw_user is not None and str(raw_user).strip():
                    sheet_owner_name = str(raw_user).strip()

            filtered_row = [
                ws.cell(row=row_idx, column=header_to_col[col_name]).value
                for col_name in TARGET_SOURCE_COLUMNS
            ]
            extracted_rows.append(filtered_row)

        if not extracted_rows:
            raise ValueError(f"'{file_path.name}' dosyasındaki 'Detay Raporu' sayfasında veri satırı yok.")

        if not sheet_owner_name:
            sheet_owner_name = file_path.stem

        extracted_rows.sort(key=lambda r: self._parse_sort_time(r[start_time_target_idx]))

        return sheet_owner_name, extracted_rows

    def _style_worksheet(self, ws, rows: list[list]) -> None:
        thin_side = Side(style="thin", color="000000")
        full_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        yellow_fill = PatternFill(fill_type="solid", start_color="FFFF00", end_color="FFFF00")
        header_font = Font(bold=True, color="000000")
        header_align = Alignment(horizontal="center", vertical="center")

        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center")

        duration_col_idx = OUTPUT_HEADERS.index("Ziyaret Süresi") + 1
        customer_col_idx = OUTPUT_HEADERS.index("Müşteri Adı") + 1

        # 1. Başlık satırı (sarı dolgu, siyah bold yazı, ortalanmış, çerçeveli)
        for col_idx, col_title in enumerate(OUTPUT_HEADERS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_title)
            cell.fill = yellow_fill
            cell.font = header_font
            cell.alignment = header_align
            cell.border = full_border

        # 2. Veri satırları
        # 2. Veri satırları
        for r_offset, row_data in enumerate(rows, start=2):
            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=r_offset, column=col_idx, value=value)
                cell.border = full_border

                if col_idx == duration_col_idx:
                    cell.alignment = center_align
                    dakika = sureyi_dakikaya_cevir(value)
                    if dakika is not None and dakika > 20.0:
                        cell.fill = UZUN_SURE_DOLGU
                        cell.font = UZUN_SURE_YAZI
                    else:
                        cell.fill = ZIYARET_DOLGU
                        cell.font = NORMAL_YAZI
                else:
                    cell.alignment = left_align
        # 3. Sola yaslama işlemi bittikten sonra sütun genişliklerini ayarla
        for col_idx in range(1, len(OUTPUT_HEADERS) + 1):
            col_letter = get_column_letter(col_idx)
            if col_idx == customer_col_idx:
                ws.column_dimensions[col_letter].width = 45
                continue

            max_len = 0
            for row_idx in range(1, len(rows) + 2):
                val = ws.cell(row=row_idx, column=col_idx).value
                text = str(val) if val is not None else ""
                if len(text) > max_len:
                    max_len = len(text)
            ws.column_dimensions[col_letter].width = max_len + 4

    def _resolve_target_path(self) -> Path | None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        selected_date = self.date_entry.get_date()
        base_name = f"{selected_date.strftime('%d.%m')} TTROTAM"
        target_path = self.output_dir / f"{base_name}.xlsx"

        if not target_path.exists():
            return target_path

        confirm = messagebox.askyesno(
            "Dosya Zaten Mevcut",
            f"'{target_path.name}' dosyası hedef klasörde zaten mevcut.\n\n"
            "Önceki dosyanın üzerine yazılmadan yeni bir adla kaydedilsin mi?",
        )
        if not confirm:
            return None

        counter = 2
        while True:
            new_candidate = self.output_dir / f"{base_name} ({counter}).xlsx"
            if not new_candidate.exists():
                return new_candidate
            counter += 1

    def _run_process(self) -> None:
        if not self.selected_files:
            messagebox.showwarning("Uyarı", "Lütfen en az bir Excel dosyası seçin.")
            return

        target_path = self._resolve_target_path()
        if target_path is None:
            self.log("İşlem kullanıcı tarafından iptal edildi (mevcut dosya korundu).")
            return

        out_wb = openpyxl.Workbook()
        default_sheet = out_wb.active
        used_sheet_names: set[str] = set()
        processed_count = 0

        for file_path in self.selected_files:
            try:
                owner_name, rows = self._validate_and_extract(file_path)
                sheet_name = self._sanitize_sheet_name(owner_name, used_sheet_names)
                used_sheet_names.add(sheet_name)

                ws = out_wb.create_sheet(title=sheet_name)
                self._style_worksheet(ws, rows)
                processed_count += 1
                self.log(f"[BAŞARILI] {file_path.name} -> '{sheet_name}' sekmesi ({len(rows)} satır)")
            except Exception as exc:
                self.log(f"[REDDEDİLDİ / HATA] {file_path.name}: {exc}")

        if processed_count == 0:
            messagebox.showerror("Hata", "Seçilen dosyalardan hiçbiri geçerli şablona uymadı. Çıktı oluşturulmadı.")
            return

        out_wb.remove(default_sheet)
        out_wb.save(target_path)
        self.log(f"Tamamlandı! {processed_count} sekme kaydedildi -> {target_path}")

        open_now = messagebox.askyesno(
            "İşlem Tamamlandı",
            f"{processed_count} dosya başarıyla işlendi ve kaydedildi:\n{target_path}\n\nDosyayı şimdi açmak ister misin?",
        )
        if open_now:
            os.startfile(target_path)