from __future__ import annotations

import base64
import json
import math
import os
import re
import shutil
import traceback
import unicodedata
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional
from uuid import uuid4

import flet as ft
import flet_camera as fc
import flet_notifications as ftn
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from PIL import Image as PILImage
from PIL import ImageOps


BLANK_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)


def _resolve_base_dir() -> Path:
    storage_data = os.getenv("FLET_APP_STORAGE_DATA")
    if storage_data:
        return Path(storage_data)
    return Path(__file__).resolve().parent


BASE_DIR = _resolve_base_dir()
DATA_DIR = BASE_DIR / "data"
ACCOUNTS_DIR = DATA_DIR / "accounts"

CATEGORIES = [
    "REPAS/JOUR",
    "HOTEL/MOTEL",
    "STAT/AVION/TAXI",
    "AUTRES",
]

CATEGORY_TO_COL = {
    "REPAS/JOUR": 5,       # E
    "HOTEL/MOTEL": 6,      # F
    "STAT/AVION/TAXI": 7,  # G
    "AUTRES": 8,           # H
}

IMAGE_FIT_COVER = getattr(getattr(ft, "BoxFit", None), "COVER", None) or getattr(
    getattr(ft, "ImageFit", None), "COVER", None
)
IMAGE_FIT_CONTAIN = getattr(getattr(ft, "BoxFit", None), "CONTAIN", None) or getattr(
    getattr(ft, "ImageFit", None), "CONTAIN", None
)


def _border_all(width: float, color: str) -> Any:
    border_cls = getattr(ft, "Border", None)
    if border_cls and hasattr(border_cls, "all"):
        return border_cls.all(width, color)
    return ft.border.all(width, color)


def _elevated_button(
    text: str,
    on_click: Any = None,
    icon: Any = None,
    height: Optional[float] = None,
    expand: bool = False,
) -> Any:
    kwargs: Dict[str, Any] = {
        "content": ft.Text(text),
        "on_click": on_click,
        "expand": expand,
    }
    if icon is not None:
        kwargs["icon"] = icon
    if height is not None:
        kwargs["height"] = height
    return ft.Button(**kwargs)


def _outlined_button(
    text: str,
    on_click: Any = None,
    icon: Any = None,
    expand: bool = False,
) -> Any:
    kwargs: Dict[str, Any] = {
        "content": ft.Text(text),
        "on_click": on_click,
        "expand": expand,
    }
    if icon is not None:
        kwargs["icon"] = icon
    cls = getattr(ft, "OutlinedButton", None) or ft.Button
    return cls(**kwargs)


def _text_button(text: str, on_click: Any = None) -> Any:
    cls = getattr(ft, "TextButton", None) or ft.Button
    return cls(content=ft.Text(text), on_click=on_click)


def slugify(name: str) -> str:
    name = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", name.strip().lower()).strip("_")
    return slug or f"compte_{uuid4().hex[:6]}"


def th_size(path: Path) -> tuple[int, int]:
    """Taille d'aperçu (80 px au plus) qui conserve les proportions."""
    with PILImage.open(path) as img:
        ratio = 80 / max(img.size)
        return max(1, round(img.width * ratio)), max(1, round(img.height * ratio))


def parse_expense_date(raw: str) -> Optional[date]:
    raw = (raw or "").strip()
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    return None


@dataclass
class AccountProfile:
    slug: str
    name: str
    submitted_by: str
    signature_path: Optional[str] = None


@dataclass
class Expense:
    id: str
    date: str
    company: str
    project_no: str
    description: str
    category: str
    amount: float
    photo_paths: List[str] = field(default_factory=list)

    @property
    def parsed_date(self) -> Optional[date]:
        return parse_expense_date(self.date)


class AccountManager:
    INDEX_PATH = DATA_DIR / "accounts.json"

    def __init__(self) -> None:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        ACCOUNTS_DIR.mkdir(parents=True, exist_ok=True)
        self.accounts: Dict[str, AccountProfile] = {}
        self.active_slug: str = ""
        self._load()

    def _load(self) -> None:
        if self.INDEX_PATH.exists():
            try:
                raw = json.loads(self.INDEX_PATH.read_text(encoding="utf-8"))
                self.active_slug = raw.get("active_slug", "")
                for item in raw.get("accounts", []):
                    prof = AccountProfile(**item)
                    self.accounts[prof.slug] = prof
            except Exception:
                self.accounts = {}

        if self.active_slug not in self.accounts:
            self.active_slug = next(iter(self.accounts), "")

    def _save(self) -> None:
        payload = {
            "active_slug": self.active_slug,
            "accounts": [asdict(p) for p in self.accounts.values()],
        }
        self.INDEX_PATH.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    def account_dir(self, slug: str) -> Path:
        p = ACCOUNTS_DIR / slug
        for sub in ("", "receipts", "archives", "exports"):
            (p / sub).mkdir(parents=True, exist_ok=True)
        return p

    def create_account(self, name: str, submitted_by: str) -> AccountProfile:
        base_slug = slugify(name)
        slug = base_slug
        i = 2
        while slug in self.accounts:
            slug = f"{base_slug}_{i}"
            i += 1
        self.account_dir(slug)
        prof = AccountProfile(
            slug=slug,
            name=name.strip(),
            submitted_by=(submitted_by or name).strip(),
            signature_path=None,
        )
        self.accounts[slug] = prof
        self.active_slug = slug
        self._save()
        return prof

    def delete_account(self, slug: str) -> None:
        """Supprime le compte, ses factures, ses photos et ses archives."""
        if slug not in self.accounts:
            return
        shutil.rmtree(ACCOUNTS_DIR / slug, ignore_errors=True)
        del self.accounts[slug]
        if self.active_slug == slug:
            self.active_slug = next(iter(self.accounts), "")
        self._save()

    def set_active(self, slug: str) -> None:
        if slug in self.accounts:
            self.active_slug = slug
            self._save()

    def update_profile(self, submitted_by: str, signature_source: Optional[str]) -> None:
        prof = self.accounts[self.active_slug]
        prof.submitted_by = submitted_by.strip() or prof.name
        if signature_source and Path(signature_source).exists():
            acc_dir = self.account_dir(prof.slug)
            ext = Path(signature_source).suffix.lower() or ".png"
            dest = acc_dir / f"signature{ext}"
            if Path(signature_source).resolve() != dest.resolve():
                shutil.copy2(signature_source, dest)
            prof.signature_path = str(dest)
        self._save()

    @property
    def active(self) -> AccountProfile:
        return self.accounts[self.active_slug]


class ExpenseStorage:
    def __init__(self, account_dir: Path) -> None:
        self.account_dir = account_dir
        self.receipts_dir = account_dir / "receipts"
        self.archives_dir = account_dir / "archives"
        self.exports_dir = account_dir / "exports"
        self.excel_path = account_dir / "rapport_depenses.xlsx"

    def save_photo(self, source_path: str) -> str:
        src = Path(source_path)
        ext = src.suffix.lower() if src.suffix else ".jpg"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        dest = self.receipts_dir / f"facture_{stamp}{ext}"
        shutil.copy2(src, dest)
        return str(dest)

    def _make_resized_image(
        self, src_path: str, max_wh: tuple[int, int], tag: str
    ) -> Optional[Path]:
        try:
            out = self.receipts_dir / f"_{tag}.png"
            with PILImage.open(src_path) as img:
                img = ImageOps.exif_transpose(img).convert("RGBA")
                img.thumbnail(max_wh)
                img.save(out, "PNG")
            return out
        except Exception:
            return None

    def _delete_photo(self, photo_path: Optional[str]) -> None:
        if photo_path and Path(photo_path).resolve().parent == self.receipts_dir.resolve():
            Path(photo_path).unlink(missing_ok=True)

    def save_expense(
        self,
        expenses: List[Expense],
        exp: Expense,
        photo_sources: List[str],
        profile: AccountProfile,
    ) -> None:
        """Ajoute la facture, ou remplace celle qui a le même id."""
        old = next((x for x in expenses if x.id == exp.id), None)
        kept = old.photo_paths if old else []
        exp.photo_paths = [
            src if src in kept else self.save_photo(src)
            for src in photo_sources
            if Path(src).exists()
        ]
        updated = [x for x in expenses if x.id != exp.id] + [exp]
        updated.sort(key=lambda x: x.date)
        self.write_rapport_excel(updated, self.excel_path, profile)
        expenses[:] = updated
        for photo in kept:
            if photo not in exp.photo_paths:
                self._delete_photo(photo)

    def delete_expense(
        self, expenses: List[Expense], expense_id: str, profile: AccountProfile
    ) -> None:
        old = next((x for x in expenses if x.id == expense_id), None)
        if old is None:
            return
        updated = [x for x in expenses if x.id != expense_id]
        self.write_rapport_excel(updated, self.excel_path, profile)
        expenses[:] = updated
        for photo in old.photo_paths:
            self._delete_photo(photo)

    def remove_before(
        self,
        expenses: List[Expense],
        cutoff: date,
        profile: AccountProfile,
        archive: bool,
    ) -> int:
        """Retire les factures datées avant « cutoff », avec archive ZIP au besoin."""
        old = [x for x in expenses if x.parsed_date and x.parsed_date < cutoff]
        if not old:
            return 0
        if archive:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            self.export_report(
                old, profile, None, None, date.today(), True,
                dest_file=str(self.archives_dir / f"archive_avant_{cutoff}_{stamp}.zip"),
            )
        kept = [x for x in expenses if x not in old]
        self.write_rapport_excel(kept, self.excel_path, profile)
        expenses[:] = kept
        for x in old:
            for photo in x.photo_paths:
                self._delete_photo(photo)
        return len(old)

    def load_expenses(self, path: Optional[Path] = None) -> List[Expense]:
        target = path or self.excel_path
        if not target.exists():
            return []
        wb = load_workbook(target)
        if "Pièces_jointes" not in wb.sheetnames:
            wb.close()
            return []
        ws = wb["Pièces_jointes"]
        expenses: List[Expense] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or all(v is None for v in row):
                continue
            cat = str(row[5] or "AUTRES")
            if cat not in CATEGORY_TO_COL:
                cat = "AUTRES"
            try:
                amt = float(row[6] or 0.0)
            except (ValueError, TypeError):
                amt = 0.0
            photo_rel = str(row[7] or "").strip()
            photos: List[str] = []
            for part in filter(None, photo_rel.split(";")):
                cand = Path(part) if os.path.isabs(part) else target.parent / part
                if cand.exists():
                    photos.append(str(cand))
            expenses.append(
                Expense(
                    id=str(row[0] or uuid4().hex[:8]),
                    date=str(row[1] or ""),
                    company=str(row[2] or ""),
                    project_no=str(row[3] or ""),
                    description=str(row[4] or ""),
                    category=cat,
                    amount=amt,
                    photo_paths=photos,
                )
            )
        wb.close()
        return expenses

    def write_rapport_excel(
        self,
        expenses: List[Expense],
        output_path: Path,
        profile: AccountProfile,
        start_d: Optional[date] = None,
        end_d: Optional[date] = None,
        report_date: Optional[date] = None,
    ) -> Path:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Rapport de dépenses"

        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0  # autant de pages que nécessaire
        ws.page_margins.left = 0.35
        ws.page_margins.right = 0.35
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35

        font_title = Font(name="Arial", size=16, bold=True)
        font_meta = Font(name="Arial", size=9, bold=True)
        font_note = Font(name="Arial", size=8, bold=True, italic=True)
        font_hdr = Font(name="Arial", size=8, bold=True)
        font_sub = Font(name="Arial", size=7, italic=True)
        font_cell = Font(name="Arial", size=9)
        font_total = Font(name="Arial", size=9, bold=True)

        thin = Side(style="thin", color="000000")
        med = Side(style="medium", color="000000")
        double_b = Side(style="double", color="000000")

        grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        hdr_border = Border(left=med, right=med, top=med, bottom=med)
        total_border = Border(left=thin, right=thin, top=thin, bottom=double_b)

        ws.merge_cells("A1:B1")
        ws["A1"] = ""
        ws["A1"].font = font_meta

        ws.merge_cells("C1:H1")
        ws["C1"] = "RAPPORT DE DÉPENSES"
        ws["C1"].font = font_title
        ws["C1"].alignment = Alignment(horizontal="right", vertical="center")

        d_start_str = start_d.strftime("%m / %d / %Y") if start_d else "___ / ___ / ____"
        d_end_str = end_d.strftime("%m / %d / %Y") if end_d else "___ / ___ / ____"
        ws.merge_cells("A2:H2")
        ws["A2"] = f"POUR LA PÉRIODE DU  {d_start_str}   au   {d_end_str}"
        ws["A2"].font = font_meta

        ws.merge_cells("A3:H3")
        ws["A3"] = "***S.V.P., VEUILLEZ INDIQUER UN SEUL MONTANT PAR LIGNE***"
        ws["A3"].font = font_note
        ws["A3"].alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells("A4:A5")
        ws["A4"] = "DATE\nMOIS/JOUR"
        ws.merge_cells("B4:B5")
        ws["B4"] = "DÉTAIL DES DÉPENSES\nENDROIT / COMPAGNIE"
        ws.merge_cells("C4:C5")
        ws["C4"] = "N° DE PROJET"
        ws.merge_cells("D4:D5")
        ws["D4"] = "DESCRIPTION\nNATURE DE LA DÉPENSE"
        ws.merge_cells("E4:H4")
        ws["E4"] = "MONTANT $$$"

        for col, label in {
            5: "REPAS/JOUR",
            6: "HOTEL/MOTEL",
            7: "STAT/AVION/TAXI",
            8: "AUTRES",
        }.items():
            ws.cell(row=5, column=col, value=label)

        for r in (4, 5):
            ws.row_dimensions[r].height = 22
            for c in range(1, 9):
                cell = ws.cell(row=r, column=c)
                cell.font = font_hdr if r == 4 or c >= 5 else font_sub
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
                cell.border = hdr_border

        start_row = 6
        num_rows = max(18, len(expenses))
        end_row = start_row + num_rows - 1

        for i in range(num_rows):
            r = start_row + i
            ws.row_dimensions[r].height = 20
            exp = expenses[i] if i < len(expenses) else None
            for c in range(1, 9):
                cell = ws.cell(row=r, column=c)
                cell.font = font_cell
                cell.border = grid_border
                cell.alignment = Alignment(
                    horizontal="right" if c >= 5 else "left",
                    vertical="center",
                    wrap_text=True,
                )
            if exp:
                d_obj = exp.parsed_date
                ws.cell(
                    row=r,
                    column=1,
                    value=d_obj.strftime("%m/%d") if d_obj else exp.date[:10],
                )
                ws.cell(row=r, column=2, value=exp.company)
                ws.cell(row=r, column=3, value=exp.project_no)
                ws.cell(row=r, column=4, value=exp.description)
                target_col = CATEGORY_TO_COL.get(exp.category, 8)
                amt_cell = ws.cell(row=r, column=target_col, value=round(exp.amount, 2))
                amt_cell.number_format = "#,##0.00"

        total_row = end_row + 1
        ws.row_dimensions[total_row].height = 24
        ws.merge_cells(
            start_row=total_row, start_column=1, end_row=total_row, end_column=4
        )
        ws.cell(row=total_row, column=1, value="TOTAL").font = font_total
        ws.cell(row=total_row, column=1).alignment = Alignment(
            horizontal="right", vertical="center"
        )

        for c in range(5, 9):
            col_ltr = get_column_letter(c)
            t_cell = ws.cell(
                row=total_row,
                column=c,
                value=f"=SUM({col_ltr}{start_row}:{col_ltr}{end_row})",
            )
            t_cell.font = font_total
            t_cell.number_format = "$#,##0.00"
            t_cell.alignment = Alignment(horizontal="right", vertical="center")

        for c in range(1, 9):
            ws.cell(row=total_row, column=c).border = total_border

        rep_date = report_date or date.today()
        rep_date_str = rep_date.strftime("%Y / %m / %d")
        sig_start = total_row + 2
        temp_imgs: List[Path] = []

        rows_info = [
            ("SOUMIS PAR :", profile.submitted_by, rep_date_str),
            ("SIGNATURE :", "", rep_date_str),
            ("APPROBATION :", "", "202__ / ___ / ___"),
        ]
        for idx, (lbl, val, dt_txt) in enumerate(rows_info):
            r = sig_start + idx
            ws.row_dimensions[r].height = 36 if idx == 1 else 24
            ws.cell(row=r, column=1, value=lbl).font = font_meta
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            if val:
                ws.cell(row=r, column=2, value=val).font = font_cell
            ws.cell(row=r, column=6, value=dt_txt).font = font_meta

            if idx == 1 and profile.signature_path and Path(profile.signature_path).exists():
                sig_img = self._make_resized_image(
                    profile.signature_path, (180, 42), f"sig_{profile.slug}"
                )
                if sig_img:
                    temp_imgs.append(sig_img)
                    xl_sig = XLImage(str(sig_img))
                    xl_sig.width = 140
                    xl_sig.height = 34
                    ws.add_image(xl_sig, f"B{r}")

        # En-tête répété et numéro de page sur chaque page
        ws.print_title_rows = "1:5"
        ws.oddFooter.right.text = "Page &P de &N"
        # 22 lignes par page ; la dernière en garde 18 au plus, pour que
        # le total et les signatures restent ensemble
        done = 0
        while num_rows - done > 18:
            done += min(22, num_rows - done - 1)
            ws.row_breaks.append(Break(id=start_row + done - 1))

        col_widths = {1: 12, 2: 26, 3: 14, 4: 34, 5: 14, 6: 16, 7: 16, 8: 13}
        for c, w in col_widths.items():
            ws.column_dimensions[get_column_letter(c)].width = w

        ws_meta = wb.create_sheet("Pièces_jointes")
        ws_meta.append(
            [
                "ID",
                "Date",
                "Endroit/Compagnie",
                "N° Projet",
                "Description",
                "Catégorie",
                "Montant",
                "Photo",
                "Aperçu",
            ]
        )
        for i, exp in enumerate(expenses, start=2):
            photos = [x for x in exp.photo_paths if Path(x).exists()]
            ws_meta.append(
                [
                    exp.id,
                    exp.date,
                    exp.company,
                    exp.project_no,
                    exp.description,
                    exp.category,
                    round(exp.amount, 2),
                    ";".join(os.path.relpath(x, output_path.parent) for x in photos),
                ]
            )
            for n, photo in enumerate(photos):
                th = self._make_resized_image(photo, (120, 120), f"th_{i}_{n}")
                if th:
                    temp_imgs.append(th)
                    img = XLImage(str(th))
                    img.width, img.height = th_size(th)
                    col = get_column_letter(9 + n)
                    ws_meta.column_dimensions[col].width = 13
                    ws_meta.add_image(img, f"{col}{i}")
                    ws_meta.row_dimensions[i].height = 64

        wb.save(output_path)
        wb.close()
        for p in temp_imgs:
            p.unlink(missing_ok=True)
        return output_path

    def export_report(
        self,
        expenses: List[Expense],
        profile: AccountProfile,
        start_d: Optional[date],
        end_d: Optional[date],
        report_date: date,
        as_zip: bool,
        dest_file: Optional[str] = None,
    ) -> Path:
        tag_s = start_d.isoformat() if start_d else "debut"
        tag_e = end_d.isoformat() if end_d else "fin"
        base = f"rapport_{profile.slug}_{tag_s}_au_{tag_e}"
        ext = ".zip" if as_zip else ".xlsx"
        target = Path(dest_file) if dest_file else self.exports_dir / f"{base}{ext}"
        if target.suffix.lower() != ext:
            target = target.with_suffix(ext)

        if not as_zip:
            return self.write_rapport_excel(
                expenses, target, profile, start_d, end_d, report_date
            )

        tmp_xlsx = self.exports_dir / f"_tmp_{base}.xlsx"
        self.write_rapport_excel(
            expenses, tmp_xlsx, profile, start_d, end_d, report_date
        )
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(tmp_xlsx, arcname=f"{base}.xlsx")
            seen = set()
            for exp in expenses:
                for photo in exp.photo_paths:
                    src = Path(photo)
                    if src.exists() and str(src) not in seen:
                        seen.add(str(src))
                        zf.write(src, arcname=f"photos/{src.name}")
        tmp_xlsx.unlink(missing_ok=True)
        return target


def _render_error_view(page: ft.Page, err_text: str) -> None:
    page.views.clear()
    page.views.append(
        ft.View(
            route="/error",
            padding=16,
            scroll=ft.ScrollMode.AUTO,
            controls=[
                ft.Text("Erreur au démarrage", size=20, weight=ft.FontWeight.BOLD),
                ft.Text(err_text, size=12, selectable=True),
            ],
        )
    )
    page.update()


def main(page: ft.Page) -> None:
    page.title = "Rapport de dépenses"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.padding = 16
    page.window.width = 460
    page.window.height = 880

    try:
        acct_mgr = AccountManager()
        def load_active() -> List[Expense]:
            if not acct_mgr.active_slug:
                return []
            folder = acct_mgr.account_dir(acct_mgr.active_slug)
            return ExpenseStorage(folder).load_expenses()

        expenses: List[Expense] = load_active()

        filter_start: Optional[date] = None
        filter_end: Optional[date] = None
        report_date: date = date.today()
        selected_photos: List[str] = []
        first = acct_mgr.accounts.get(acct_mgr.active_slug)
        selected_sig_path: Optional[str] = first.signature_path if first else None
        active_date_target: Optional[str] = None

        def show_snack(msg: str) -> None:
            page.show_dialog(ft.SnackBar(content=ft.Text(msg)))

        async def setup_receipt_reminders() -> None:
            if page.platform not in (
                ft.PagePlatform.ANDROID,
                ft.PagePlatform.IOS,
            ):
                return

            try:
                notifications = ftn.Notifications()
                if not await notifications.request_permissions():
                    return

                await notifications.cancel_all_pending()
                now = datetime.now()
                for notification_id, hour in ((1001, 9), (1002, 18)):
                    await notifications.schedule(
                        notification_id,
                        when=now.replace(
                            hour=hour,
                            minute=0,
                            second=0,
                            microsecond=0,
                        ),
                        title="Pense à tes factures",
                        body="Ajoute les factures de tes dépenses dans l'application.",
                        payload="/",
                        match_components=ftn.DateTimeComponents.TIME,
                    )
            except Exception as ex:
                show_snack(f"Rappels indisponibles : {ex}")

        page.run_task(setup_receipt_reminders)

        def filtered_expenses() -> List[Expense]:
            out: List[Expense] = []
            for item in expenses:
                d = item.parsed_date
                if filter_start and (d is None or d < filter_start):
                    continue
                if filter_end and (d is None or d > filter_end):
                    continue
                out.append(item)
            return out

        account_dropdown = ft.Dropdown(
            label="Compte",
            value=acct_mgr.active_slug,
            expand=True,
            border_radius=10,
            options=[
                ft.dropdown.Option(a.slug, a.name) for a in acct_mgr.accounts.values()
            ],
        )
        total_text = ft.Text("0,00 $", size=30, weight=ft.FontWeight.BOLD)
        count_text = ft.Text("0 facture", size=12, color=ft.Colors.BLUE_GREY_600)
        period_text = ft.Text("Période : toutes", size=12, color=ft.Colors.BLUE_GREY_500)
        expenses_list = ft.Column(spacing=8)

        start_date_field = ft.TextField(
            label="Début",
            read_only=True,
            expand=True,
            border_radius=10,
            prefix_icon=ft.Icons.CALENDAR_MONTH,
        )
        end_date_field = ft.TextField(
            label="Fin",
            read_only=True,
            expand=True,
            border_radius=10,
            prefix_icon=ft.Icons.CALENDAR_MONTH,
        )
        report_date_field = ft.TextField(
            label="Date du rapport",
            value=report_date.isoformat(),
            read_only=True,
            border_radius=10,
            prefix_icon=ft.Icons.EVENT_AVAILABLE,
        )
        archive_cutoff_field = ft.TextField(
            label="Date pivot archive",
            value="2026-12-12",
            read_only=True,
            border_radius=10,
            prefix_icon=ft.Icons.CALENDAR_MONTH,
        )

        expense_date_field = ft.TextField(
            label="Date de la dépense",
            read_only=True,
            border_radius=12,
            prefix_icon=ft.Icons.CALENDAR_MONTH,
        )

        company_field = ft.TextField(label="Titre (endroit / compagnie)", border_radius=12)
        project_field = ft.TextField(label="N° de projet", border_radius=12)
        desc_field = ft.TextField(
            label="Description / Nature de la dépense",
            multiline=True,
            min_lines=2,
            border_radius=12,
        )
        amount_field = ft.TextField(
            label="Montant ($)", keyboard_type=ft.KeyboardType.NUMBER, border_radius=12
        )
        category_dropdown = ft.Dropdown(
            label="Catégorie",
            value="REPAS/JOUR",
            border_radius=12,
            options=[ft.dropdown.Option(c) for c in CATEGORIES],
        )
        photo_strip = ft.Row(wrap=True, spacing=8)
        photo_label = ft.Text("Aucune photo", size=12, color=ft.Colors.BLUE_GREY_500)

        submitted_by_field = ft.TextField(
            label="Soumis par (nom complet)",
            value=first.submitted_by if first else "",
            border_radius=12,
        )
        sig_preview = ft.Image(
            src=selected_sig_path or BLANK_PNG,
            width=220,
            height=70,
            fit=IMAGE_FIT_CONTAIN,
            visible=bool(selected_sig_path),
        )

        def show_photos() -> None:
            def remove(path: str) -> None:
                selected_photos.remove(path)
                show_photos()

            photo_strip.controls = [
                ft.Column(
                    spacing=0,
                    controls=[
                        ft.Image(src=x, width=100, height=100, fit=IMAGE_FIT_COVER),
                        ft.IconButton(
                            icon=ft.Icons.CLOSE,
                            tooltip="Retirer",
                            on_click=lambda _, x=x: remove(x),
                        ),
                    ],
                )
                for x in selected_photos
            ]
            count = len(selected_photos)
            photo_label.value = f"{count} photo(s)" if count else "Aucune photo"
            page.update()

        def switch_account(slug: str) -> None:
            nonlocal expenses, selected_sig_path
            acct_mgr.set_active(slug)
            expenses = load_active()
            prof = acct_mgr.active
            submitted_by_field.value = prof.submitted_by
            selected_sig_path = prof.signature_path
            sig_preview.src = prof.signature_path or BLANK_PNG
            sig_preview.visible = bool(prof.signature_path)
            open_home_view(None)

        account_dropdown.on_select = lambda e: switch_account(e.control.value)

        def on_date_change(e: Any) -> None:
            nonlocal filter_start, filter_end, report_date
            val = getattr(e.control, "value", None)
            if not val or not active_date_target:
                return
            d = val.astimezone().date() if isinstance(val, datetime) else val
            if active_date_target == "start":
                filter_start = d
                start_date_field.value = d.isoformat()
                refresh_home()
            elif active_date_target == "end":
                filter_end = d
                end_date_field.value = d.isoformat()
                refresh_home()
            elif active_date_target == "report":
                report_date = d
                report_date_field.value = d.isoformat()
                page.update()
            elif active_date_target == "expense":
                expense_date_field.value = d.isoformat()
                page.update()
            elif active_date_target == "archive":
                archive_cutoff_field.value = d.isoformat()
                page.update()

        date_picker = ft.DatePicker(
            first_date=datetime(2020, 1, 1),
            last_date=datetime(2035, 12, 31),
            on_change=on_date_change,
        )

        def open_dp(target: str, base: Optional[date]) -> None:
            nonlocal active_date_target
            active_date_target = target
            b = base or date.today()
            dt_val = datetime(b.year, b.month, b.day)
            date_picker.value = dt_val
            page.show_dialog(date_picker)

        expense_date_field.on_click = lambda _: open_dp(
            "expense", parse_expense_date(expense_date_field.value or "")
        )
        start_date_field.on_click = lambda _: open_dp("start", filter_start)
        end_date_field.on_click = lambda _: open_dp("end", filter_end)
        report_date_field.on_click = lambda _: open_dp("report", report_date)
        archive_cutoff_field.on_click = lambda _: open_dp(
            "archive", parse_expense_date(archive_cutoff_field.value or "")
        )

        file_picker = ft.FilePicker()  # service : aucun ajout à page.overlay

        async def pick_images(multiple: bool) -> List[str]:
            files = await file_picker.pick_files(
                allow_multiple=multiple, file_type=ft.FilePickerFileType.IMAGE
            )
            return [f.path for f in files or [] if f.path]

        async def pick_photo(_: Any) -> None:
            selected_photos.extend(
                x for x in await pick_images(True) if x not in selected_photos
            )
            show_photos()

        async def pick_signature(_: Any) -> None:
            nonlocal selected_sig_path
            found = await pick_images(False)
            if found:
                picked = found[0]
                selected_sig_path = picked
                sig_preview.src = picked
                sig_preview.visible = True
                page.update()

        async def open_camera(_: Any) -> None:
            if page.web or page.platform not in (
                ft.PagePlatform.ANDROID,
                ft.PagePlatform.IOS,
            ):
                show_snack("La caméra fonctionne sur téléphone. Utilise « Bibliothèque ».")
                return

            camera = fc.Camera(expand=True)

            async def capture(_: Any) -> None:
                capture_button.on_tap = None
                page.update()
                try:
                    data = await camera.take_picture()
                    tmp = DATA_DIR / f"tmp_{uuid4().hex}.jpg"
                    tmp.write_bytes(data)
                except Exception as ex:
                    capture_button.on_tap = capture
                    show_snack(f"Photo impossible : {ex}")
                    page.update()
                    return
                selected_photos.append(str(tmp))
                show_photos()
                close_camera()

            def close_camera(_: Any = None) -> None:
                if page.views[-1].route == "/camera":
                    page.views.pop()
                    page.update()

            capture_button = ft.GestureDetector(
                content=ft.Container(
                    width=82,
                    height=82,
                    bgcolor=ft.Colors.WHITE,
                    border=_border_all(4, ft.Colors.WHITE),
                    border_radius=41,
                    alignment=ft.Alignment.CENTER,
                    shadow=ft.BoxShadow(
                        blur_radius=8,
                        color=ft.Colors.with_opacity(0.35, ft.Colors.BLACK),
                    ),
                    content=ft.Container(
                        width=60,
                        height=60,
                        bgcolor=ft.Colors.WHITE,
                        border=_border_all(2, ft.Colors.BLUE_GREY_300),
                        border_radius=30,
                    ),
                ),
            )
            page.views.append(
                ft.View(
                    route="/camera",
                    appbar=ft.AppBar(
                        title=ft.Text("Caméra"),
                        leading=ft.IconButton(ft.Icons.ARROW_BACK, on_click=close_camera),
                    ),
                    controls=[
                        ft.Stack(
                            expand=True,
                            controls=[
                                camera,
                                ft.Container(
                                    left=0,
                                    right=0,
                                    bottom=32,
                                    alignment=ft.Alignment.CENTER,
                                    content=capture_button,
                                ),
                            ],
                        )
                    ],
                )
            )
            page.update()
            try:
                cameras = await camera.get_available_cameras()
                back = next(
                    (c for c in cameras if c.lens_direction == fc.CameraLensDirection.BACK),
                    cameras[0],
                )
                await camera.initialize(
                    description=back,
                    resolution_preset=fc.ResolutionPreset.HIGH,
                    enable_audio=False,
                    image_format_group=fc.ImageFormatGroup.JPEG,
                )
                capture_button.on_tap = capture
                page.update()
            except Exception as ex:
                close_camera()
                show_snack(f"Caméra inaccessible : {ex}")

        async def save_to_device(source: Path) -> None:
            mobile = page.platform in (ft.PagePlatform.ANDROID, ft.PagePlatform.IOS)
            dest = await file_picker.save_file(
                file_name=source.name,
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=[source.suffix.lstrip(".")],
                src_bytes=source.read_bytes() if mobile or page.web else None,
            )
            if not dest and not page.web:
                return
            if not mobile and not page.web:
                target = Path(dest).with_suffix(source.suffix)
                shutil.copy2(source, target)
            show_snack("Fichier enregistré.")

        async def export(as_zip: bool) -> None:
            try:
                subset = filtered_expenses()
                if not subset:
                    show_snack("Aucune facture dans cette période.")
                    return
                st = ExpenseStorage(acct_mgr.account_dir(acct_mgr.active_slug))
                out = st.export_report(
                    subset, acct_mgr.active, filter_start, filter_end, report_date, as_zip
                )
                await save_to_device(out)
            except Exception as ex:
                show_snack(f"Échec de l'exportation : {ex}")

        async def export_excel(_: Any) -> None:
            await export(False)

        async def export_zip(_: Any) -> None:
            await export(True)

        def refresh_home() -> None:
            subset = filtered_expenses()
            total_text.value = f"{sum(x.amount for x in subset):,.2f} $".replace(",", " ")
            count_text.value = f"{len(subset)} facture(s)"
            period_text.value = f"Période : {filter_start or 'début'} → {filter_end or 'fin'}"
            expenses_list.controls.clear()
            for item in reversed(subset):
                expenses_list.controls.append(
                    ft.Container(
                        padding=12,
                        border_radius=12,
                        on_click=lambda _, x=item: open_add_view(None, x),
                        bgcolor=ft.Colors.WHITE,
                        border=_border_all(1, ft.Colors.BLUE_GREY_200),
                        content=ft.Row(
                            controls=[
                                ft.Column(
                                    spacing=2,
                                    expand=True,
                                    controls=[
                                        ft.Text(
                                            f"{item.company} — {item.category}",
                                            weight=ft.FontWeight.W_600,
                                        ),
                                        ft.Text(
                                            f"{item.date[:10]}  {item.description}",
                                            size=12,
                                            color=ft.Colors.BLUE_GREY_600,
                                        ),
                                    ],
                                ),
                                ft.Text(
                                    f"{item.amount:,.2f} $".replace(",", " "),
                                    weight=ft.FontWeight.BOLD,
                                ),
                                ft.IconButton(
                                    icon=ft.Icons.DELETE_OUTLINE,
                                    tooltip="Supprimer",
                                    on_click=lambda _, x=item: confirm_delete(x),
                                ),
                            ]
                        ),
                    )
                )
            page.update()

        def close_dialog() -> None:
            page.pop_dialog()

        def confirm_delete(item: Expense) -> None:
            def delete(_: Any) -> None:
                close_dialog()
                st = ExpenseStorage(acct_mgr.account_dir(acct_mgr.active_slug))
                st.delete_expense(expenses, item.id, acct_mgr.active)
                refresh_home()
                show_snack("Facture supprimée.")

            page.show_dialog(
                ft.AlertDialog(
                    modal=True,
                    title=ft.Text("Supprimer la facture ?"),
                    content=ft.Text(f"{item.company} : {item.amount:.2f} $"),
                    actions=[
                        _text_button("Annuler", on_click=lambda _: close_dialog()),
                        _elevated_button("Supprimer", on_click=delete),
                    ],
                )
            )

        def clear_period(_: Any) -> None:
            nonlocal filter_start, filter_end
            filter_start = filter_end = None
            start_date_field.value = end_date_field.value = ""
            refresh_home()

        def open_archive_view(_: Any = None) -> None:
            st = ExpenseStorage(acct_mgr.account_dir(acct_mgr.active_slug))

            def confirm(archive: bool) -> None:
                cutoff = parse_expense_date(archive_cutoff_field.value or "")
                count = sum(
                    1 for x in expenses if x.parsed_date and x.parsed_date < cutoff
                )
                if not count:
                    show_snack("Aucune facture avant cette date.")
                    return

                def run(_: Any) -> None:
                    close_dialog()
                    try:
                        st.remove_before(expenses, cutoff, acct_mgr.active, archive)
                    except Exception as ex:
                        show_snack(f"Opération impossible : {ex}")
                        return
                    open_archive_view()
                    show_snack("Factures archivées." if archive else "Factures supprimées.")

                verb = "Archiver" if archive else "Supprimer définitivement"
                page.show_dialog(
                    ft.AlertDialog(
                        modal=True,
                        title=ft.Text(f"{verb} ?"),
                        content=ft.Text(f"{count} facture(s) avant le {cutoff}."),
                        actions=[
                            _text_button("Annuler", on_click=lambda _: close_dialog()),
                            _elevated_button("Confirmer", on_click=run),
                        ],
                    )
                )

            def archive_row(path: Path) -> Any:
                async def download(_: Any) -> None:
                    try:
                        await save_to_device(path)
                    except Exception as ex:
                        show_snack(f"Échec du téléchargement : {ex}")

                def remove(_: Any) -> None:
                    def yes(_: Any) -> None:
                        close_dialog()
                        path.unlink(missing_ok=True)
                        open_archive_view()

                    page.show_dialog(
                        ft.AlertDialog(
                            modal=True,
                            title=ft.Text("Supprimer l'archive ?"),
                            content=ft.Text(path.name),
                            actions=[
                                _text_button("Annuler", on_click=lambda _: close_dialog()),
                                _elevated_button("Supprimer", on_click=yes),
                            ],
                        )
                    )

                return ft.Row(
                    controls=[
                        ft.Text(path.name, size=12, expand=True),
                        ft.IconButton(ft.Icons.DOWNLOAD, on_click=download),
                        ft.IconButton(ft.Icons.DELETE_OUTLINE, on_click=remove),
                    ]
                )

            files = sorted(st.archives_dir.glob("*.zip"), reverse=True)
            page.views.clear()
            page.views.append(
                ft.View(
                    route="/archives",
                    padding=16,
                    scroll=ft.ScrollMode.AUTO,
                    appbar=ft.AppBar(
                        title=ft.Text("Archives"),
                        leading=ft.IconButton(
                            ft.Icons.ARROW_BACK, on_click=lambda _: open_home_view(None)
                        ),
                    ),
                    controls=[
                        ft.Text("Factures datées avant le :"),
                        archive_cutoff_field,
                        _elevated_button(
                            "Archiver", icon=ft.Icons.ARCHIVE, on_click=lambda _: confirm(True)
                        ),
                        _outlined_button(
                            "Supprimer définitivement",
                            icon=ft.Icons.DELETE_FOREVER,
                            on_click=lambda _: confirm(False),
                        ),
                        ft.Divider(),
                        *([archive_row(f) for f in files] or [ft.Text("Aucune archive.")]),
                    ],
                )
            )
            page.update()

        def open_new_account_dialog(_: ft.ControlEvent) -> None:
            name_in = ft.TextField(label="Nom du compte (ex. Fred, Anne)")
            sub_in = ft.TextField(label="Nom affiché dans Soumis par")

            def create(_: ft.ControlEvent) -> None:
                if not (name_in.value or "").strip():
                    return
                prof = acct_mgr.create_account(
                    name_in.value, sub_in.value or name_in.value
                )
                account_dropdown.options = [
                    ft.dropdown.Option(a.slug, a.name) for a in acct_mgr.accounts.values()
                ]
                account_dropdown.value = prof.slug
                close_dialog()
                switch_account(prof.slug)
                show_snack(f"Compte « {prof.name} » créé.")

            dlg = ft.AlertDialog(
                modal=True,
                title=ft.Text("Nouveau compte"),
                content=ft.Column(tight=True, spacing=10, controls=[name_in, sub_in]),
                actions=[
                    _text_button("Annuler", on_click=lambda _: close_dialog()),
                    _elevated_button("Créer", on_click=create),
                ],
            )
            page.show_dialog(dlg)

        def confirm_delete_account(_: Any) -> None:
            prof = acct_mgr.active

            def delete(_: Any) -> None:
                close_dialog()
                acct_mgr.delete_account(prof.slug)
                account_dropdown.options = [
                    ft.dropdown.Option(a.slug, a.name) for a in acct_mgr.accounts.values()
                ]
                account_dropdown.value = acct_mgr.active_slug or None
                if acct_mgr.active_slug:
                    switch_account(acct_mgr.active_slug)
                else:
                    expenses.clear()
                    open_home_view(None)
                show_snack(f"Compte « {prof.name} » supprimé.")

            page.show_dialog(
                ft.AlertDialog(
                    modal=True,
                    title=ft.Text(f"Supprimer le compte « {prof.name} » ?"),
                    content=ft.Text(
                        "Ses factures, photos et archives seront effacées "
                        "définitivement."
                    ),
                    actions=[
                        _text_button("Annuler", on_click=lambda _: close_dialog()),
                        _elevated_button("Supprimer", on_click=delete),
                    ],
                )
            )

        def open_profile_view(_: ft.ControlEvent) -> None:
            submitted_by_field.value = acct_mgr.active.submitted_by
            sig = selected_sig_path or acct_mgr.active.signature_path
            sig_preview.src = sig or BLANK_PNG
            sig_preview.visible = bool(sig)

            def save_prof(_: ft.ControlEvent) -> None:
                acct_mgr.update_profile(
                    submitted_by_field.value or "", selected_sig_path
                )
                st = ExpenseStorage(acct_mgr.account_dir(acct_mgr.active_slug))
                st.write_rapport_excel(
                    expenses,
                    st.excel_path,
                    acct_mgr.active,
                    filter_start,
                    filter_end,
                    report_date,
                )
                open_home_view(None)
                show_snack("Signature et nom enregistrés en mémoire pour ce compte.")

            page.views.clear()
            page.views.append(
                ft.View(
                    route="/profile",
                    padding=18,
                    appbar=ft.AppBar(
                        title=ft.Text(f"Profil — {acct_mgr.active.name}"),
                        leading=ft.IconButton(
                            ft.Icons.ARROW_BACK, on_click=lambda _: open_home_view(None)
                        ),
                    ),
                    controls=[
                        submitted_by_field,
                        _elevated_button(
                            "Importer une signature (PNG/JPG)",
                            icon=ft.Icons.DRAW,
                            on_click=pick_signature,
                        ),
                        sig_preview,
                        _elevated_button(
                            "Enregistrer le profil",
                            icon=ft.Icons.CHECK,
                            on_click=save_prof,
                        ),
                    ],
                )
            )
            page.update()

        def open_add_view(_: Any, existing: Optional[Expense] = None) -> None:
            selected_photos[:] = existing.photo_paths if existing else []
            expense_date_field.value = (
                existing.date[:10] if existing else date.today().isoformat()
            )
            company_field.value = existing.company if existing else ""
            project_field.value = existing.project_no if existing else ""
            desc_field.value = existing.description if existing else ""
            amount_field.value = f"{existing.amount:.2f}" if existing else ""
            category_dropdown.value = existing.category if existing else "REPAS/JOUR"
            show_photos()

            def save_exp(_: ft.ControlEvent) -> None:
                try:
                    amt = float(re.sub(r"[\s$]", "", amount_field.value or "").replace(",", "."))
                    if not math.isfinite(amt) or amt <= 0:
                        raise ValueError
                except ValueError:
                    show_snack("Montant invalide.")
                    return
                st = ExpenseStorage(acct_mgr.account_dir(acct_mgr.active_slug))
                exp = Expense(
                    id=existing.id if existing else uuid4().hex[:8],
                    date=expense_date_field.value or date.today().isoformat(),
                    company=(company_field.value or "").strip() or "Sans nom",
                    project_no=(project_field.value or "").strip(),
                    description=(desc_field.value or "").strip(),
                    category=category_dropdown.value or "AUTRES",
                    amount=amt,
                )
                try:
                    st.save_expense(expenses, exp, selected_photos, acct_mgr.active)
                except Exception as ex:
                    show_snack(f"Enregistrement impossible : {ex}")
                    return
                for tmp in DATA_DIR.glob("tmp_*.jpg"):
                    tmp.unlink(missing_ok=True)
                open_home_view(None)
                show_snack("Facture modifiée." if existing else "Facture ajoutée.")

            page.views.clear()
            page.views.append(
                ft.View(
                    route="/add",
                    padding=18,
                    appbar=ft.AppBar(
                        title=ft.Text("Modifier la facture" if existing else "Nouvelle facture"),
                        leading=ft.IconButton(
                            ft.Icons.ARROW_BACK, on_click=lambda _: open_home_view(None)
                        ),
                    ),
                    controls=[
                        ft.Column(
                            spacing=12,
                            scroll=ft.ScrollMode.AUTO,
                            expand=True,
                            controls=[
                                expense_date_field,
                                company_field,
                                project_field,
                                category_dropdown,
                                amount_field,
                                desc_field,
                                ft.Row(
                                    controls=[
                                        _outlined_button(
                                            "Caméra",
                                            icon=ft.Icons.CAMERA_ALT,
                                            expand=True,
                                            on_click=open_camera,
                                        ),
                                        _outlined_button(
                                            "Bibliothèque",
                                            icon=ft.Icons.PHOTO_LIBRARY,
                                            expand=True,
                                            on_click=pick_photo,
                                        ),
                                    ]
                                ),
                                photo_label,
                                photo_strip,
                                _elevated_button(
                                    "Enregistrer",
                                    icon=ft.Icons.CHECK,
                                    height=48,
                                    on_click=save_exp,
                                ),
                            ],
                        )
                    ],
                )
            )
            page.update()

        def open_home_view(_: Optional[ft.ControlEvent]) -> None:
            page.views.clear()
            if not acct_mgr.accounts:
                page.views.append(
                    ft.View(
                        route="/",
                        padding=24,
                        controls=[
                            ft.SafeArea(
                                content=ft.Column(
                                    spacing=16,
                                    controls=[
                                        ft.Container(height=48),
                                        ft.Text("Bienvenue", size=28),
                                        ft.Text("Crée un compte pour commencer."),
                                        _elevated_button(
                                            "Créer un compte",
                                            icon=ft.Icons.PERSON_ADD,
                                            height=52,
                                            on_click=open_new_account_dialog,
                                        ),
                                    ],
                                )
                            )
                        ],
                    )
                )
                page.update()
                return
            page.views.append(
                ft.View(
                    route="/",
                    padding=16,
                    bgcolor=ft.Colors.BLUE_GREY_50,
                    scroll=ft.ScrollMode.AUTO,
                    controls=[
                        ft.Row(
                            controls=[
                                account_dropdown,
                                ft.IconButton(
                                    icon=ft.Icons.PERSON_ADD,
                                    tooltip="Nouveau compte",
                                    on_click=open_new_account_dialog,
                                ),
                                ft.IconButton(
                                    icon=ft.Icons.DRAW,
                                    tooltip="Nom & signature",
                                    on_click=open_profile_view,
                                ),
                                ft.IconButton(
                                    icon=ft.Icons.PERSON_REMOVE,
                                    tooltip="Supprimer le compte",
                                    on_click=confirm_delete_account,
                                ),
                            ]
                        ),
                        ft.Container(
                            padding=16,
                            border_radius=16,
                            bgcolor=ft.Colors.WHITE,
                            border=_border_all(1, ft.Colors.BLUE_GREY_200),
                            content=ft.Column(
                                spacing=2,
                                controls=[
                                    ft.Text("Total à rembourser", size=12),
                                    total_text,
                                    count_text,
                                    period_text,
                                ],
                            ),
                        ),
                        ft.Row(
                            controls=[
                                _elevated_button(
                                    "Ajouter une facture",
                                    icon=ft.Icons.ADD,
                                    height=52,
                                    expand=True,
                                    on_click=open_add_view,
                                ),
                            ]
                        ),
                        ft.Row(spacing=8, controls=[start_date_field, end_date_field]),
                        report_date_field,
                        ft.Row(
                            controls=[
                                _text_button("Toutes les dates", on_click=clear_period),
                                _text_button("Archives", on_click=open_archive_view),
                            ]
                        ),
                        ft.Row(
                            spacing=8,
                            controls=[
                                _outlined_button(
                                    "Excel",
                                    icon=ft.Icons.TABLE_CHART,
                                    expand=True,
                                    on_click=export_excel,
                                ),
                                _outlined_button(
                                    "ZIP + Photos",
                                    icon=ft.Icons.FOLDER_ZIP,
                                    expand=True,
                                    on_click=export_zip,
                                ),
                            ],
                        ),
                        expenses_list,
                        ft.Container(height=48),
                    ],
                )
            )
            page.views[0].controls = [
                ft.SafeArea(
                    content=ft.Column(
                        spacing=12,
                        controls=[ft.Container(height=24), *page.views[0].controls],
                    )
                )
            ]
            refresh_home()

        open_home_view(None)
    except Exception:
        _render_error_view(page, traceback.format_exc())


if __name__ == "__main__":
    ft.run(main)
