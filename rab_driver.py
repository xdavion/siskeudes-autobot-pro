"""
Win32 Automation Driver for Siskeudes 2026 v2.09 — Penganggaran APBDesa -> :: RAB Rinci ::
(SILTAP Perangkat Desa, Tunjangan Perangkat Desa, dan seluruh Rincian Belanja RAB).

Mapped directly from live Siskeudes v2.09 Win32 hierarchy (ui_snapshot.json):
  TFormMenuAnggaran ("..:: Data Penganggaran APBDesa")
    -> TFormRABKeg ("FormRABKeg")
      -> TPageControl
        -> TTabSheet (" :: RAB Rinci :: ")
          -> outer TGroupBox
             - TBitBtn: T&ambah, &Ubah, &Hapus, &Batal, &Simpan, &Cetak, Tutup
             - TDBGrid (daftar rincian RAB)
             - TDBEdit (Nomor Urut — top row, narrow)
             - TDBEdit (Uraian — below Nomor Urut, wide, Max.50Chr)
             - left TGroupBox ("") -> 3 read-only TDBEdit (Anggaran, Perubahan, Jumlah)
             - right TGroupBox ("[ Rincian ]"):
                 - TDBEdit (Jumlah Satuan — row 1 left)
                 - TDBEdit (Satuan — row 1 right)
                 - TDBEdit (Harga Satuan — row 2)
                 - TDBLookupComboBox (Sumberdana — row 3, enabled ONLY in edit/insert mode)
"""

from __future__ import annotations

import ctypes
import threading
import time
from dataclasses import dataclass
from typing import Callable

import pyperclip
from pywinauto import Desktop, keyboard, mouse

from excel_template import format_nilai_for_siskeudes_typing
from rab_data import (
    format_qty_for_typing,
    resolve_sumberdana_label,
    resolve_sumberdana_search_text,
)
from siskeudes_driver import (
    SPEED_PROFILES,
    BotStoppedError,
    SpeedProfile,
    is_esc_pressed as _esc_pressed,
)

user32 = ctypes.windll.user32
GWL_STYLE = -16
ES_READONLY = 0x0800
BM_CLICK = 0x00F5
EM_SETSEL = 0x00B1

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        user32.SetProcessDPIAware()
    except Exception:
        pass


class RabNotReadyError(RuntimeError):
    """Raised when Siskeudes Data Penganggaran -> :: RAB Rinci :: is not open or ready."""


class RabPopupError(RuntimeError):
    """Raised when Siskeudes shows a validation/warning dialog during RAB input."""


@dataclass
class RabControls:
    main_win: object
    tab_sheet: object
    outer_box: object
    rincian_box: object
    btn_tambah: object
    btn_simpan: object
    btn_batal: object
    edit_no_urut: object
    edit_uraian: object
    edit_jumlah: object
    edit_satuan: object
    edit_harga: object
    combo_sumberdana: object
    edit_anggaran: object | None


@dataclass
class RabRowResult:
    status: str  # SUKSES | SIMULASI | ERROR
    nomor_urut: str = ""
    uraian: str = ""
    anggaran_terbaca: str = ""
    sumberdana: str = ""
    catatan: str = ""


def _is_readonly_edit(ctrl) -> bool:
    try:
        style = user32.GetWindowLongW(ctrl.handle, GWL_STYLE)
        return bool(style & ES_READONLY)
    except Exception:
        return False


def _send_keys_safe(text: str, pause: float = 0.025) -> None:
    """Type plain text safely via pywinauto without special-key interpretation."""
    escaped = []
    for ch in text:
        if ch in "+^%~(){}[]":
            escaped.append("{" + ch + "}")
        elif ch == " ":
            escaped.append("{SPACE}")
        else:
            escaped.append(ch)
    keyboard.send_keys("".join(escaped), pause=pause, with_spaces=True)


class SiskeudesRabDriver:
    def __init__(
        self,
        stop_event: threading.Event | None = None,
        pause_event: threading.Event | None = None,
        log_cb: Callable[[str], None] | None = None,
        speed: SpeedProfile | None = None,
    ):
        self.stop_event = stop_event or threading.Event()
        self.pause_event = pause_event or threading.Event()
        self.log_cb = log_cb or (lambda msg: None)
        self.speed = speed or SPEED_PROFILES["Normal (Disarankan - Online)"]
        self.desktop = Desktop(backend="win32")

    def log(self, msg: str) -> None:
        self.log_cb(msg)

    def _guard(self) -> None:
        if _esc_pressed():
            self.stop_event.set()
            raise BotStoppedError("Dihentikan oleh tombol ESC (Stop Darurat).")
        if self.stop_event.is_set():
            raise BotStoppedError("Dihentikan oleh pengguna.")
        while self.pause_event.is_set():
            if _esc_pressed() or self.stop_event.is_set():
                self.stop_event.set()
                raise BotStoppedError("Dihentikan saat sedang pause.")
            time.sleep(0.1)

    def _sleep(self, seconds: float) -> None:
        end = time.monotonic() + max(0.0, seconds)
        while time.monotonic() < end:
            self._guard()
            time.sleep(min(0.06, max(0.0, end - time.monotonic())))

    def _click_center(self, ctrl) -> None:
        r = ctrl.rectangle()
        cx = (r.left + r.right) // 2
        cy = (r.top + r.bottom) // 2
        mouse.click(coords=(cx, cy))

    def _click_button_reliable(self, ctrl) -> None:
        r = ctrl.rectangle()
        cx = (r.left + r.right) // 2
        cy = (r.top + r.bottom) // 2
        mouse.move(coords=(cx, cy))
        time.sleep(0.04)
        mouse.press(coords=(cx, cy))
        time.sleep(0.06)
        mouse.release(coords=(cx, cy))

    def _check_siskeudes_popup(self, main_pid: int) -> str | None:
        for w in self.desktop.windows():
            try:
                if w.process_id() != main_pid or not w.is_visible():
                    continue
                if w.class_name() == "#32770":
                    title = (w.window_text() or "").strip()
                    texts = []
                    for c in w.descendants():
                        if c.class_name() == "Static":
                            t = (c.window_text() or "").strip()
                            if t:
                                texts.append(t)
                    body = " | ".join(texts)
                    return f"{title}: {body}" if body else title
            except Exception:
                continue
        return None

    def find_rab_window(self):
        candidates = []
        for w in self.desktop.windows():
            try:
                if not w.is_visible():
                    continue
                cls = w.class_name()
                ttl = w.window_text() or ""
                if cls == "TFormMenuAnggaran" or "penganggaran apbdesa" in ttl.lower():
                    candidates.append(w)
            except Exception:
                continue
        if not candidates:
            raise RabNotReadyError(
                "Jendela '..:: Data Penganggaran APBDesa' (TFormMenuAnggaran) tidak ditemukan. "
                "Buka Siskeudes -> Data Entri -> Penganggaran -> Isian Data Anggaran -> Belanja -> tab ':: RAB Rinci ::'."
            )
        enabled = [w for w in candidates if w.is_enabled()]
        return enabled[0] if enabled else candidates[0]

    def resolve_controls(self) -> RabControls:
        main_win = self.find_rab_window()
        tab_sheet = None
        for c in main_win.descendants():
            try:
                if not c.is_visible():
                    continue
                if c.class_name() == "TTabSheet" and "rab rinci" in (c.window_text() or "").lower():
                    tab_sheet = c
                    break
            except Exception:
                continue

        if tab_sheet is None:
            raise RabNotReadyError(
                "Tab ':: RAB Rinci ::' belum terbuka. Pilih Bidang -> Kegiatan -> Rekening Belanja, "
                "lalu klik tab ':: RAB Rinci ::' di Siskeudes."
            )

        # Find outer TGroupBox (direct child of tab_sheet)
        outer_box = None
        for c in tab_sheet.children():
            try:
                if c.is_visible() and c.class_name() == "TGroupBox":
                    outer_box = c
                    break
            except Exception:
                continue
        if outer_box is None:
            raise RabNotReadyError("Panel utama ':: RAB Rinci ::' tidak ditemukan.")

        buttons: dict[str, object] = {}
        direct_edits: list[object] = []
        inner_groupboxes: list[object] = []

        for c in outer_box.children():
            try:
                if not c.is_visible():
                    continue
                cls = c.class_name()
                txt = (c.window_text() or "").strip()
                if cls == "TBitBtn":
                    low = txt.replace("&", "").lower()
                    if "tambah" in low:
                        buttons["tambah"] = c
                    elif "simpan" in low:
                        buttons["simpan"] = c
                    elif "batal" in low:
                        buttons["batal"] = c
                elif cls == "TDBEdit":
                    direct_edits.append(c)
                elif cls == "TGroupBox":
                    inner_groupboxes.append(c)
            except Exception:
                continue

        for req in ("tambah", "simpan", "batal"):
            if req not in buttons:
                raise RabNotReadyError(f"Tombol '{req.title()}' pada tab ':: RAB Rinci ::' tidak ditemukan.")

        if len(direct_edits) < 2:
            raise RabNotReadyError("Kotak input 'Nomor Urut' dan 'Uraian' tidak ditemukan.")
        direct_edits.sort(key=lambda e: e.rectangle().top)
        edit_no_urut = direct_edits[0]
        edit_uraian = direct_edits[1]

        # Identify '[ Rincian ]' groupbox (right) and Anggaran groupbox (left)
        rincian_box = None
        left_box = None
        for gb in inner_groupboxes:
            txt = (gb.window_text() or "").lower()
            if "rincian" in txt:
                rincian_box = gb
            else:
                left_box = gb

        if rincian_box is None and len(inner_groupboxes) >= 2:
            inner_groupboxes.sort(key=lambda g: g.rectangle().left)
            left_box = inner_groupboxes[0]
            rincian_box = inner_groupboxes[-1]

        if rincian_box is None:
            raise RabNotReadyError("Kotak '[ Rincian ]' (Jumlah Satuan, Harga Satuan, Sumberdana) tidak ditemukan.")

        rincian_edits: list[object] = []
        combo_sumberdana = None
        for c in rincian_box.children():
            try:
                if not c.is_visible():
                    continue
                cls = c.class_name()
                if cls == "TDBEdit":
                    rincian_edits.append(c)
                elif cls == "TDBLookupComboBox" or "combobox" in cls.lower():
                    combo_sumberdana = c
            except Exception:
                continue

        if len(rincian_edits) < 3 or combo_sumberdana is None:
            raise RabNotReadyError(
                f"Kontrol dalam '[ Rincian ]' tidak lengkap (edit={len(rincian_edits)}, combo={combo_sumberdana is not None})."
            )

        # Sort by row (grouped within 8px vertically) then left-to-right
        rincian_edits.sort(key=lambda e: (e.rectangle().top // 10, e.rectangle().left))
        edit_jumlah = rincian_edits[0]
        edit_satuan = rincian_edits[1]
        edit_harga = rincian_edits[2]

        edit_anggaran = None
        if left_box is not None:
            left_edits = [c for c in left_box.children() if c.is_visible() and c.class_name() == "TDBEdit"]
            if left_edits:
                left_edits.sort(key=lambda e: e.rectangle().top)
                edit_anggaran = left_edits[0]

        return RabControls(
            main_win=main_win,
            tab_sheet=tab_sheet,
            outer_box=outer_box,
            rincian_box=rincian_box,
            btn_tambah=buttons["tambah"],
            btn_simpan=buttons["simpan"],
            btn_batal=buttons["batal"],
            edit_no_urut=edit_no_urut,
            edit_uraian=edit_uraian,
            edit_jumlah=edit_jumlah,
            edit_satuan=edit_satuan,
            edit_harga=edit_harga,
            combo_sumberdana=combo_sumberdana,
            edit_anggaran=edit_anggaran,
        )

    def _is_edit_mode(self, ctrl: RabControls) -> bool:
        try:
            if ctrl.combo_sumberdana.is_enabled():
                return True
        except Exception:
            pass
        return not _is_readonly_edit(ctrl.edit_uraian)

    def preflight_check(self) -> tuple[bool, str]:
        try:
            ctrl = self.resolve_controls()
        except RabNotReadyError as exc:
            return False, str(exc)
        except Exception as exc:
            return False, f"Gagal membaca form RAB Rinci: {exc}"

        if not ctrl.main_win.is_enabled():
            return False, "Jendela Penganggaran APBDesa sedang tertutup popup lain. Tutup popup di Siskeudes dulu."
        if self._is_edit_mode(ctrl) or not ctrl.btn_tambah.is_enabled():
            return False, "Form RAB Rinci sedang dalam mode input/edit. Klik 'Batal' atau 'Simpan' dulu di Siskeudes."
        return True, "SIAP! Terhubung ke 'Data Penganggaran APBDesa -> :: RAB Rinci ::' (tombol Tambah aktif)."

    def _clear_delphi_edit(self, edit_ctrl) -> None:
        """Reliably clear any Delphi TDBEdit (classic Delphi TDBEdit ignores Ctrl+A!)."""
        self._click_center(edit_ctrl)
        self._sleep(0.06)
        try:
            user32.SendMessageW(edit_ctrl.handle, EM_SETSEL, 0, -1)
        except Exception:
            pass
        self._sleep(0.03)
        keyboard.send_keys("{BACKSPACE}", pause=0.02)
        self._sleep(0.05)

        # Double-check read-back; if any characters remain (e.g. 'Ls'), wipe with Shift+Home + Backspace loop
        rem = (edit_ctrl.window_text() or "").strip()
        if rem:
            keyboard.send_keys("{END}+{HOME}{BACKSPACE}", pause=0.02)
            self._sleep(0.04)
            rem = (edit_ctrl.window_text() or "").strip()
            if rem:
                keyboard.send_keys("{END}" + ("{BACKSPACE}" * (len(rem) + 4)) + "{HOME}" + ("{DELETE}" * 4), pause=0.015)
                self._sleep(0.05)

    def _focus_and_paste(self, edit_ctrl, text: str, verify: bool = True) -> None:
        self._guard()
        self._clear_delphi_edit(edit_ctrl)
        pyperclip.copy(text)
        keyboard.send_keys("^v", pause=0.03)
        self._sleep(0.10)
        if verify:
            got = (edit_ctrl.window_text() or "").strip()
            if got != text.strip():
                self._clear_delphi_edit(edit_ctrl)
                _send_keys_safe(text, pause=0.02)
                self._sleep(0.08)

    def _focus_and_type(self, edit_ctrl, text: str) -> None:
        self._guard()
        self._clear_delphi_edit(edit_ctrl)
        _send_keys_safe(text, pause=0.02)
        self._sleep(0.08)

    def _select_sumberdana(self, combo_ctrl, sumberdana_raw: str) -> str:
        """Select Sumberdana in Delphi TDBLookupComboBox via incremental keyboard lookup (skipped if locked by Siskeudes)."""
        self._guard()
        target_label = resolve_sumberdana_label(sumberdana_raw)
        try:
            if not combo_ctrl.is_enabled():
                self.log(f"   Sumberdana sudah otomatis/terkunci oleh Siskeudes (dilewati).")
                return target_label or "Otomatis Siskeudes"
        except Exception:
            pass

        search_text = resolve_sumberdana_search_text(sumberdana_raw)
        if not search_text:
            return ""

        r = combo_ctrl.rectangle()
        # Click inside the text area (left side, away from dropdown arrow) to give clean keyboard focus
        click_x = min(r.left + 28, (r.left + r.right) // 2)
        click_y = (r.top + r.bottom) // 2
        mouse.click(coords=(click_x, click_y))
        self._sleep(0.14)

        # Delphi TDBLookupComboBox incremental search works cleanly when typing quickly (<1.5s)
        _send_keys_safe(search_text, pause=0.022)
        self._sleep(0.18)

        # Commit selection cleanly via TAB
        keyboard.send_keys("{TAB}", pause=0.03)
        self._sleep(0.12)
        return target_label

    def _wait_edit_mode(self, ctrl: RabControls, want_edit: bool, timeout: float) -> bool:
        end = time.monotonic() + timeout
        while time.monotonic() < end:
            self._guard()
            is_ed = self._is_edit_mode(ctrl)
            if is_ed == want_edit:
                return True
            time.sleep(0.10)
        return False

    def input_single_row(
        self,
        nomor_urut: str,
        uraian: str,
        jumlah_satuan: float,
        satuan: str,
        harga_satuan: float,
        sumberdana: str,
        use_custom_no_urut: bool = True,
        dry_run: bool = False,
    ) -> RabRowResult:
        self._guard()
        ctrl = self.resolve_controls()
        main_pid = ctrl.main_win.process_id()

        try:
            ctrl.main_win.set_focus()
        except Exception:
            pass
        self._sleep(0.15)

        if self._is_edit_mode(ctrl) or not ctrl.btn_tambah.is_enabled():
            raise RabNotReadyError("Tombol Tambah tidak aktif (form masih dalam mode edit).")

        # 1. Klik Tambah
        self.log("   Klik tombol Tambah...")
        self._click_button_reliable(ctrl.btn_tambah)
        if not self._wait_edit_mode(ctrl, want_edit=True, timeout=min(8.0, self.speed.server_timeout)):
            # Fallback WM_CLICK
            try:
                user32.SendMessageW(ctrl.btn_tambah.handle, BM_CLICK, 0, 0)
            except Exception:
                pass
            if not self._wait_edit_mode(ctrl, want_edit=True, timeout=6.0):
                raise TimeoutError("Form RAB Rinci tidak masuk mode input setelah klik Tambah.")
        self._sleep(self.speed.step_delay)

        # 2. Nomor Urut (isi jika user minta atau jika Siskeudes membiarkannya kosong)
        cur_no = (ctrl.edit_no_urut.window_text() or "").strip()
        target_no = (nomor_urut or "").strip()
        if target_no and (use_custom_no_urut or not cur_no):
            if cur_no != target_no:
                self._focus_and_type(ctrl.edit_no_urut, target_no)
        final_no = (ctrl.edit_no_urut.window_text() or "").strip() or target_no

        # 3. Uraian (Max 50 chars)
        uraian_clean = uraian.strip()[:50]
        self._focus_and_paste(ctrl.edit_uraian, uraian_clean, verify=True)

        # 4. Jumlah Satuan
        qty_str = format_qty_for_typing(jumlah_satuan)
        self._focus_and_type(ctrl.edit_jumlah, qty_str)

        # 5. Satuan
        self._focus_and_paste(ctrl.edit_satuan, satuan.strip()[:20], verify=True)

        # 6. Harga Satuan + TAB supaya Siskeudes menghitung Anggaran otomatis
        harga_str = format_nilai_for_siskeudes_typing(harga_satuan)
        self._focus_and_type(ctrl.edit_harga, harga_str)
        keyboard.send_keys("{TAB}", pause=0.03)
        self._sleep(0.15)

        # 7. Sumberdana (TDBLookupComboBox)
        sd_label = self._select_sumberdana(ctrl.combo_sumberdana, sumberdana)

        # Check calculated Anggaran read-back
        anggaran_txt = ""
        if ctrl.edit_anggaran is not None:
            try:
                anggaran_txt = (ctrl.edit_anggaran.window_text() or "").strip()
            except Exception:
                pass

        # Check unexpected popup before save
        pop = self._check_siskeudes_popup(main_pid)
        if pop:
            raise RabPopupError(f"Siskeudes menampilkan pesan sebelum Simpan: {pop}")

        if dry_run:
            return RabRowResult(
                status="SIMULASI",
                nomor_urut=final_no,
                uraian=uraian_clean,
                anggaran_terbaca=anggaran_txt,
                sumberdana=sd_label,
                catatan=f"Simulasi OK (Sumber: {sd_label}, Anggaran: {anggaran_txt or '-'}) — belum diklik Simpan.",
            )

        # 8. Klik Simpan + tunggu kembali ke browse mode (combo_sumberdana disabled & btn_tambah enabled)
        self.log(f"   Menyimpan No.{final_no} '{uraian_clean}' ({qty_str} {satuan} x {harga_str}, {sd_label})...")
        self._click_button_reliable(ctrl.btn_simpan)

        save_deadline = time.monotonic() + self.speed.server_timeout
        retried = False
        while time.monotonic() < save_deadline:
            self._guard()
            pop = self._check_siskeudes_popup(main_pid)
            if pop:
                raise RabPopupError(f"Siskeudes menolak simpan: {pop}")

            if (not self._is_edit_mode(ctrl)) and ctrl.btn_tambah.is_enabled():
                self._sleep(self.speed.after_enter_delay)
                return RabRowResult(
                    status="SUKSES",
                    nomor_urut=final_no,
                    uraian=uraian_clean,
                    anggaran_terbaca=anggaran_txt,
                    sumberdana=sd_label,
                    catatan=f"OK ({sd_label})",
                )

            if not retried and (save_deadline - time.monotonic()) < (self.speed.server_timeout - 2.5):
                retried = True
                self.log("   Mengirim ulang klik Simpan (BM_CLICK)...")
                try:
                    user32.SendMessageW(ctrl.btn_simpan.handle, BM_CLICK, 0, 0)
                except Exception:
                    pass
            time.sleep(0.15)

        raise TimeoutError(
            "Timeout menunggu Siskeudes selesai menyimpan baris RAB. "
            "Cek apakah ada pesan error di layar Siskeudes atau Sumberdana belum terpilih."
        )
