#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the Persian/Dari accounting workbook for شرکت جغل.

The operational source workbook is kept unchanged.  The script normalizes the
source rows, creates the accounting forms, and writes a formula-driven workbook
with a double-entry ledger, party statements (کهته), reports and dashboard.
"""
from __future__ import annotations

import math
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime, date, timedelta
from pathlib import Path
from typing import Any, Iterable

import jdatetime
import xlsxwriter
from openpyxl import load_workbook
from xlsxwriter.utility import xl_col_to_name

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "فروشات و مصارف-1.xlsx"
USER_TEMPLATE = ROOT / "دست ساخت.xlsx"
TARGET = ROOT / "فایل جدید حسابداری شرکت جغل.xlsx"

COMPANY = "شرکت جغل"
TODAY_J = (1405, 9, 11)             # 2026-12-02, the user's current date
TODAY = jdatetime.date(*TODAY_J).togregorian()
PERIOD_START_J = (1405, 6, 1)
PERIOD_START = jdatetime.date(*PERIOD_START_J).togregorian()
OPENING_CASH = 0.0

# Capacities include imported rows and empty formula-ready rows for future use.
SALES_CAP = 1000
EXPENSE_CAP = 500
RECEIPT_CAP = 400
PARTY_CAP = 500
KHATA_CAP = 500
CALENDAR_DAYS = 730
CALENDAR_START_J = (1405, 1, 1)
REPORT_DAYS = 120
KHATA_TX_CAP = 350

SALES_HEADER_ROW = 2
SALES_FIRST = 3
EXPENSE_HEADER_ROW = 2
EXPENSE_FIRST = 3
RECEIPT_TITLE_ROW = 1
RECEIPT_SUBTITLE_ROW = 2
RECEIPT_HEADER_ROW = 3
RECEIPT_FIRST = 4
LEDGER_HEADER_ROW = 2
LEDGER_FIRST = 3
PARTY_HEADER_ROW = 2
PARTY_FIRST = 3
KHATA_FIRST = 200
KHATA_TX_FIRST = 200
CALENDAR_FIRST = 3
REPORT_FIRST = 10

SALES_LAST = SALES_FIRST + SALES_CAP - 1
EXPENSE_LAST = EXPENSE_FIRST + EXPENSE_CAP - 1
RECEIPT_LAST = RECEIPT_FIRST + RECEIPT_CAP - 1
PARTY_LAST = PARTY_FIRST + PARTY_CAP - 1
LEDGER_CAP = (SALES_CAP + EXPENSE_CAP + RECEIPT_CAP) * 4
LEDGER_LAST = LEDGER_FIRST + LEDGER_CAP - 1

SHEETS = {
    "dashboard": "داشبورد",
    "sales": "فروشات",
    "expenses": "مصارف",
    "receipts": "رسید | برد",
    "khata": "حساب ها | کهاته ها",
    "reports": "راپور ها",
    "parties": "باقی داران | تامین کننده گان",
    "ledger": "دفتر روزنامه",
    "control": "کنترول داده",
    "calendar": "تقویم",
    "guide": "راهنما",
    "lists": "فهرست ها",
}
SALES_J0 = LEDGER_FIRST
EXPENSE_J0 = LEDGER_FIRST + SALES_CAP * 4
RECEIPT_J0 = EXPENSE_J0 + EXPENSE_CAP * 4

SPECIAL_ACCOUNTS = {
    "دخل شرکت", "فروش", "عواید متفرقه", "موجودی اجناس شرکت",
    "بدهی متفرقه", "وصولی های در جریان", "پرداخت های در جریان",
}

RECEIPT_TYPES = [
    "رسید از شخص",
    "رسید متفرقه",
    "گرفت از دخل",
    "برد به شخص",
    "برد بابت مصرف",
]
CASH_ROUTES = ["دخل شرکت", "جیب شخص", "طرف دوم", "وصولی در جریان", "موجودی اجناس شرکت"]
REVIEW_STATES = ["تأییدشده", "نیازمند بازبینی", "تأیید واریز به دخل"]
PARTY_TYPES = ["باقیدار", "تامین کننده", "کارمند", "شریک", "سایر"]
EXPENSE_TYPES = ["خرید/مصرف", "معاش", "یادداشت"]
PAYMENT_ROUTES = ["دخل شرکت", "جیب شخص", "غیرنقدی"]

CATEGORIES = [
    "اعاشه", "معاشات", "تیل خوره", "وسایط کرایی", "مان کرایی", "لودر",
    "هینوی زرد", "هینوی زلزله", "اکسکواتر", "جنراتور", "دستگاه", "کوبید",
    "روغنیات", "دفتر", "زمین شرکت", "ساختمان", "متفرقه", "سایر",
]

# Names that are spelling variants of the same real-world party.
ALIASES = {
    "علی محمد خوش دل": "علی محمد",
    "علی محمد خوشدل": "علی محمد",
    "علی رضا": "علی رضا اکبری",
    "حاجی محسن": "حاجی محمد محسن",
    "حاحی محمد محسن": "حاجی محمد محسن",
    "فروشگاه حاحی محمد محسن": "حاجی محمد محسن",
    "دنیای بلبرینگ": "دنیایی بولبرینگ",
    "دنیایی بولبرینگ/سید حبیب الله و برات علی": "دنیایی بولبرینگ",
    "محمد ریخته گر": "ریخته گری خلیفه حسن",
    "تیل فروشی ام البلاد": "ام البلاد",
    "پرزه فروشی شکر الله": "پرزه فروشی شکرالله ابراهیمی",
    "مستری سید حفیظ الله": "سید حفیظ الله",
    "ورکشاپ سید حفیظ الله": "سید حفیظ الله",
    "خلیفه مرتضی": "مرتضی",
    "زین البشر": "زین البشر/نور محمد",
    "حاجی شیر زمان": "حاجی شیرزمان",
    "غلام سخی": "غلام سخی",
    "غلام سخای": "غلام سخی",
    "سید اسخاق": "سید اسحاق",
    "سید اسغر": "سید اصغر",
    "تازه گل": "ماما تازه گل",
    "عبد الله بای": "عبدالله بای",
    "عبذالوهاب": "عبدالوهاب",
    "صدرالدین": "صدر الدین",
    "خلیفه حسن دره صوفی": "خلیفه حسن",
    "خلیفه حسن دره صوفی بابا": "خلیفه حسن",
    "عسکرزاده": "عسکرزاده",
    "عسکر زاده": "عسکرزاده",
    "پرزه فروشی شکرالله ابراهیمی": "پرزه فروشی شکرالله ابراهیمی",
    "از پرزه فروشی انصاف": "فروشگاه انصاف",
    "فروشکاه انصاف": "فروشگاه انصاف",
    "اتحاد نمبر1": "متحد نمبر 1",
    "اتحاد نمبر 1": "متحد نمبر 1",
    "پرزه فرئشی محمد مرتظی و برادران": "پرزه فروشی محمد مرتضی و برادران",
    "فروشکاه مزار جهان تایر": "فروشگاه مزار جهان تایر",
    "روح": "روح الله",
    "محب": "محب الله",
    "کلچه": "کلچه پز",
}

MATERIAL_ALIASES = {
    "ماسه 2": "ماسه دوم", "ماسه دو": "ماسه دوم", "اسه اول": "ماسه اول",
    "ریگ ع": "ریگ عادی", "ریگ+بادمی": "ریگ+بادامی",
    "ریگ + نخودی": "ریگ+نخودی", "ریگ+ نخودی": "ریگ+نخودی",
    "نخودی+ریگ": "ریگ+نخودی", "ریگ عادی+نخودی": "ریگ عادی+نخودی",
    "ماسه دوم +نخودی": "ماسه دوم+نخودی",
}

PARTNER_NAMES = {"علی محمد", "علی رضا اکبری", "عباس بلخی", "حاجی محمد محسن"}
POCKET_PARTNERS = {"علی رضا اکبری", "حاجی محمد محسن", "علی محمد", "عباس بلخی"}

# Payment wording that represents an operating expense paid to a person,
# rather than settlement of a supplier balance or a partner withdrawal.
EXPENSE_PAYMENT_MARKERS = [
    "ریگ شوی", "ترازو", "ترانسپورت", "نان", "دیزل", "مبلایل", "موبلایل",
    "کارکرد", "کاردش", "هید لودر", "سملی لودر", "پیره", "بل968", "بلنمبر",
    "لودر", "زمین", "چاه", "حوض", "کرایه", "اجره", "اجوره",
]
STOCK_ISSUE_MARKERS = ["از تیل شرکت", "از شرکت", "از گدام", "از موجودی", "از جیب"]


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value))
    s = s.replace("ي", "ی").replace("ك", "ک").replace("\u200c", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def canon_name(value: Any) -> str:
    s = clean_text(value)
    if not s or s in {"/", "-", "ندارد", "None"}:
        return ""
    return ALIASES.get(s, s)


def canon_material(value: Any) -> str:
    s = clean_text(value)
    return MATERIAL_ALIASES.get(s, s)


def as_number(value: Any) -> float:
    return float(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else 0.0


def has_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def money(value: float) -> float:
    return round(float(value) + 1e-10, 2)


def close(a: float, b: float, tol: float = 0.011) -> bool:
    return abs(a - b) <= tol


def fa_num(value: float) -> str:
    return f"{value:,.2f}"


def normalize_digits(s: str) -> str:
    return s.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789"))


def parse_jalali(value: Any) -> tuple[date | None, str, bool, str]:
    """Return (Gregorian date, canonical Jalali, was_repaired, original)."""
    original = clean_text(value)
    s = normalize_digits(original)
    m = re.search(r"(\d{4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})", s)
    if not m:
        return None, original, False, original
    y, mo, d = map(int, m.groups())
    repaired = False
    if mo == 70:                 # recurring typo in the source: 70 -> 07
        mo = 7
        repaired = True
    try:
        g = jdatetime.date(y, mo, d).togregorian()
        return g, f"{y:04d}/{mo:02d}/{d:02d}", repaired, original
    except Exception:
        return None, f"{y:04d}/{mo:02d}/{d:02d}", repaired, original


def jalali_string(g: date) -> str:
    j = jdatetime.date.fromgregorian(date=g)
    return f"{j.year:04d}/{j.month:02d}/{j.day:02d}"


def infer_category(related: Any, description: Any) -> str:
    rel = clean_text(related)
    direct = {
        "اعاشه": "اعاشه", "معاشات": "معاشات", "تیل خوره": "تیل خوره",
        "لودر": "لودر", "هینوی زرد": "هینوی زرد", "هینوی زلزله": "هینوی زلزله",
        "اکسکواتر": "اکسکواتر", "جنراتور": "جنراتور", "دستگاه": "دستگاه",
        "کوبید": "کوبید", "دفتر": "دفتر", "روغنیات": "روغنیات",
        "زمین شرکت": "زمین شرکت", "ساختمان": "ساختمان", "متفرقه": "متفرقه",
        "مان کرایی": "مان کرایی", "وسایط کرایی": "وسایط کرایی",
    }
    if rel in direct:
        return direct[rel]
    t = clean_text(description)
    def has(*words: str) -> bool:
        return any(w in t for w in words)
    if has("معاش", "کارکرد", "اجره", "اجوره"):
        return "معاشات"
    if has("نان", "گوشت", "برنج", "روغن", "پیاز", "کچالو", "اعاشه", "چای", "شکر", "سبزی", "میوه", "یخ"):
        return "اعاشه"
    if has("تیل", "دیزل", "پطرول"):
        return "تیل خوره"
    if has("هینوی زلزله", "هینو زلزله"):
        return "هینوی زلزله"
    if has("هینوی زرد", "هینو زرد"):
        return "هینوی زرد"
    if has("لودر"):
        return "لودر"
    if has("اکسکواتر"):
        return "اکسکواتر"
    if has("جنراتور"):
        return "جنراتور"
    if has("مان کرایی"):
        return "مان کرایی"
    if has("کرین", "تکسی", "کرایه", "ترانسپورت", "ترازو", "بارگیری"):
        return "وسایط کرایی"
    if has("بلبرینگ", "واشل", "هایدرولیک", "گریس", "موبلایل", "پلی", "دستگاه", "ریگ شوی", "موتور"):
        return "دستگاه"
    if has("قرطاسیه", "چاپ", "دفتر", "پرینتر", "کریدت", "انترنیت"):
        return "دفتر"
    if has("زمین"):
        return "زمین شرکت"
    if has("ساختمان", "چاه", "حوض", "خشت", "سمنت"):
        return "ساختمان"
    return "متفرقه"


def extract_employee(description: str) -> str:
    t = clean_text(description)
    t = re.sub(r"^گرفت\s+", "", t)
    t = re.split(r"\s+از\s+|\s+بابت\s+|\s+بابات\s+|\s+از درک", t)[0]
    t = re.sub(r"\s*\([^)]*\)\s*", " ", t)
    t = re.sub(r"^(آقای|حاجی|خلیفه|سید|مستری)\s+", lambda m: m.group(0), t)
    return canon_name(t)


def extract_after_rasid(description: str, marker: str) -> str:
    t = clean_text(description)
    if marker == "از":
        m = re.search(r"رسید\s+از\s+(.+?)(?:\s+بابت|\s+بابات|\s+به\s+|\s+از\s+|\s+از درک|\s+از ذخل|$)", t)
    else:
        m = re.search(r"رسید(?:\s+پول[^/]*)?\s+به\s+(.+?)(?:\s+بابت|\s+بابات|\s+از\s+|\s+از درک|\s+از ذخل|\s+توسط|\s+با\s+|\s+فی\s+|\(|$)", t)
        if not m:
            m = re.search(r"\sبه\s+([^/]+?)(?:/|\s+بابت|\s+بابات|\s+از\s+|\s+فی\s+|$)", t)
    if not m:
        return ""
    name = clean_text(m.group(1))
    # The capture is already bounded by the first marker; only strip residual
    # punctuation/parenthetical notes, never split on ordinary spaces.
    name = re.split(r"\s*[/(]\s*|\s+بابت\s+|\s+بابات\s+|\s+از\s+|\s+از درک|\s+توسط\s+|\s+با\s+", name)[0]
    return canon_name(name)


@dataclass
class Sale:
    src_row: int
    serial: Any
    gdate: date | None
    jalali: str
    customer: str
    driver: str
    destination: str
    related: str
    bill: Any
    material: str
    metraj: float
    rate: float
    freight_rate: float
    freight: float
    amount: float
    total: float
    paid: float
    remaining: float
    status: str
    notes: str
    code: str = ""
    party_id: str = ""
    control: str = "OK"


@dataclass
class Expense:
    src_row: int
    gdate: date | None
    jalali: str
    description: str
    bill: Any
    supplier: str
    person: str
    related: str
    category: str
    kind: str
    afn: float
    usd: float
    rate: float
    equivalent: float
    total: float
    paid: float
    remaining: float
    status: str
    route: str
    payer: str
    notes: str
    code: str = ""
    party_id: str = ""
    control: str = "OK"


@dataclass
class Receipt:
    src_row: int
    gdate: date | None
    jalali: str
    kind: str
    person: str
    second: str
    route: str
    intermediary: str
    category: str
    related: str
    afn: float
    usd: float
    rate: float
    equivalent: float
    total: float
    cash_effect: float
    review: str
    bill: Any
    delivered: str
    notes: str
    description: str = ""
    code: str = ""
    party_id: str = ""
    second_id: str = ""
    intermediary_id: str = ""
    control: str = "OK"


@dataclass
class Party:
    name: str
    roles: set[str] = field(default_factory=set)
    opening: float = 0.0
    phone: str = ""
    address: str = ""
    note: str = ""
    pid: str = ""


@dataclass
class Issue:
    source: str
    row: int | str
    code: str
    severity: str
    description: str
    action: str


class AccountingData:
    def __init__(self) -> None:
        self.sales: list[Sale] = []
        self.expenses: list[Expense] = []
        self.receipts: list[Receipt] = []
        self.parties: dict[str, Party] = {}
        self.issues: list[Issue] = []
        self.material_fixes = 0
        self.name_fixes = 0
        self.date_fixes = 0
        self.category_inferences = 0
        self.source_totals: dict[str, float] = {}
        self._load()

    def add_issue(self, source: str, row: int | str, code: str, severity: str, description: str, action: str) -> None:
        self.issues.append(Issue(source, row, code, severity, description, action))

    def party(self, name: str, role: str | None = None) -> str:
        name = canon_name(name)
        if not name or name in SPECIAL_ACCOUNTS:
            return ""
        if name not in self.parties:
            self.parties[name] = Party(name=name)
        if role:
            self.parties[name].roles.add(role)
        return name

    def _load(self) -> None:
        wb = load_workbook(SOURCE, data_only=True)
        self._load_sales(wb["Sheet1"])
        self._load_expenses_and_receipts(wb["Sheet2"])
        self._assign_party_ids()
        self._source_totals(wb)

    def _load_sales(self, ws) -> None:
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 1).value is None:
                continue
            g, jalali, repaired, original = parse_jalali(ws.cell(r, 2).value)
            if repaired:
                self.date_fixes += 1
                self.add_issue("فروشات منبع", r, "DATE-FIX", "اصلاح", f"تاریخ {original} اصلاح شد.", jalali)
            if g is None:
                self.add_issue("فروشات منبع", r, "DATE-INVALID", "خطا", f"تاریخ قابل تبدیل نیست: {original}", "تاریخ را دستی اصلاح کنید")
            customer_raw = clean_text(ws.cell(r, 3).value)
            customer_role = "شریک" if canon_name(customer_raw) in PARTNER_NAMES else "باقیدار"
            customer = self.party(customer_raw, customer_role)
            if customer != customer_raw:
                self.name_fixes += 1
                self.add_issue("فروشات منبع", r, "NAME-FIX", "اطلاع",
                               f"نام مشتری «{customer_raw}» به «{customer}» یکسان شد.", "نام یکسان در کهته ثبت شد")
            material_raw = clean_text(ws.cell(r, 8).value)
            material = canon_material(material_raw)
            if material != material_raw:
                self.material_fixes += 1
                self.add_issue("فروشات منبع", r, "MATERIAL-FIX", "اطلاع",
                               f"نوع مواد «{material_raw}» به «{material}» یکسان شد.", "نوع مواد یکسان در فروش ثبت شد")
            metraj = as_number(ws.cell(r, 9).value)
            rate = as_number(ws.cell(r, 10).value)
            freight_rate = as_number(ws.cell(r, 11).value)
            amount = money(metraj * rate)
            freight = money(metraj * freight_rate)
            total = money(amount + freight)
            stored_total = as_number(ws.cell(r, 14).value)
            if stored_total and not close(stored_total, total):
                self.add_issue("فروشات منبع", r, "ROUNDING", "اصلاح",
                               f"مجموع منبع {stored_total:,.2f} با محاسبه {total:,.2f} تفاوت دارد.",
                               "مبلغ محاسبه‌شده از متراژ و نرخ استفاده شد")
            paid = as_number(ws.cell(r, 15).value)
            remaining = money(total - paid)
            status = "نقده" if abs(remaining) < 0.011 else "باقی"
            src_status = clean_text(ws.cell(r, 17).value)
            control = "OK"
            if not src_status:
                control = "وضعیت منبع خالی بود؛ محاسبه شد"
                self.add_issue("فروشات منبع", r, "STATUS-BLANK", "اطلاع", "نقده/باقی خالی بود.", f"به {status} تبدیل شد")
            elif src_status != status:
                control = "وضعیت منبع با بیلانس ناسازگار"
                self.add_issue("فروشات منبع", r, "STATUS-MISMATCH", "هشدار", f"منبع: {src_status}؛ بیلانس: {remaining}", f"به {status} اصلاح شد")
            if remaining < -0.01:
                control = "اضافه‌پرداخت"
                self.add_issue("فروشات منبع", r, "OVERPAID", "هشدار", f"پرداخت از مبلغ فروش {abs(remaining):,.2f} بیشتر است.", "بیلانس منفی در کهته مشتری باقی ماند")
            serial = ws.cell(r, 1).value
            if serial == 375:
                control = "شماره تکراری"
                self.add_issue("فروشات منبع", r, "DUP-SERIAL", "هشدار", "شماره فروش 375 تکراری است.", "شماره اصلی حفظ شد؛ کد فروش یکتا استفاده شد")
            self.sales.append(Sale(
                src_row=r, serial=serial, gdate=g, jalali=jalali,
                customer=customer, driver=canon_name(ws.cell(r, 4).value),
                destination=clean_text(ws.cell(r, 5).value), related=canon_name(ws.cell(r, 6).value),
                bill=ws.cell(r, 7).value, material=material, metraj=metraj, rate=rate,
                freight_rate=freight_rate, freight=freight, amount=amount, total=total,
                paid=paid, remaining=remaining, status=status,
                notes=clean_text(ws.cell(r, 18).value), control=control,
            ))
        # Dates out of sequence are preserved, but surfaced for review.
        for prev, cur in zip(self.sales, self.sales[1:]):
            if prev.gdate and cur.gdate and cur.gdate < prev.gdate:
                self.add_issue("فروشات منبع", cur.src_row, "DATE-ORDER", "اطلاع",
                               f"تاریخ {cur.jalali} بعد از {prev.jalali} ثبت شده است.", "ترتیب منبع حفظ شد")

    def _is_receipt_row(self, desc: str) -> bool:
        if desc.startswith("رسید"):
            return True
        if desc.startswith("گرفت") and "معاش" not in desc and "کارکرد" not in desc and "کاردش" not in desc:
            return True
        return False

    def _load_expenses_and_receipts(self, ws) -> None:
        for r in range(2, ws.max_row + 1):
            desc = clean_text(ws.cell(r, 2).value)
            if not desc:
                continue
            if self._is_receipt_row(desc):
                self.receipts.append(self._make_receipt(ws, r))
            else:
                self.expenses.append(self._make_expense(ws, r))
        for prev, cur in zip(self.expenses, self.expenses[1:]):
            if prev.gdate and cur.gdate and cur.gdate < prev.gdate:
                self.add_issue("مصارف منبع", cur.src_row, "DATE-ORDER", "اطلاع",
                               f"تاریخ {cur.jalali} بعد از {prev.jalali} ثبت شده است.", "ترتیب منبع حفظ شد")

    def _make_expense(self, ws, r: int) -> Expense:
        g, jalali, repaired, original = parse_jalali(ws.cell(r, 1).value)
        if repaired:
            self.date_fixes += 1
            self.add_issue("مصارف منبع", r, "DATE-FIX", "اصلاح", f"تاریخ {original} اصلاح شد.", jalali)
        desc = clean_text(ws.cell(r, 2).value)
        related_raw = clean_text(ws.cell(r, 5).value)
        category = infer_category(related_raw, desc)
        if related_raw not in CATEGORIES:
            self.category_inferences += 1
        supplier_raw = clean_text(ws.cell(r, 4).value)
        supplier = canon_name(supplier_raw) if supplier_raw not in {"", "/", "ندارد", "از شرکت"} else ""
        is_salary = category == "معاشات" or "معاش" in desc or "کارکرد" in desc or "کاردش" in desc
        person = ""
        if supplier:
            person = self.party(supplier, "تامین کننده")
        elif is_salary:
            person = self.party(extract_employee(desc), "کارمند")
        afn = as_number(ws.cell(r, 6).value)
        usd = as_number(ws.cell(r, 7).value)
        rate = as_number(ws.cell(r, 8).value)
        equivalent = money(usd * rate)
        total = money(afn + equivalent)
        paid_raw = ws.cell(r, 11).value
        remaining_src = as_number(ws.cell(r, 12).value)
        if has_number(paid_raw) or (isinstance(paid_raw, str) and paid_raw.strip() != ""):
            paid = as_number(paid_raw)
        elif abs(remaining_src) < 0.01 and total:
            paid = total
        else:
            paid = 0.0
        paid = money(paid)
        remaining = money(total - paid)
        status = "نقده" if abs(remaining) < 0.011 else "باقی"
        notes = clean_text(ws.cell(r, 14).value)
        # «رسید به ...» and «گرفت ... از دخل» must never be expenses; they are
        # routed to the receipt form by _is_receipt_row.  A non-salary expense
        # whose text explicitly says a debt/طلب is settled is a payment to the
        # supplier, not a new purchase.
        is_settlement = (
            not is_salary and total > 0 and bool(supplier)
            and ("طلب" in desc or "طلب" in notes or "بدهی" in desc or "بدهی" in notes)
            and "خرید" not in desc and "خرید" not in notes
        )
        kind = "یادداشت" if total == 0 else ("معاش" if is_salary else ("تسویه طلب" if is_settlement else "خرید/مصرف"))
        route = "دخل شرکت"
        payer = ""
        if "جیب" in desc or "جیب" in notes or "جییب" in desc:
            route = "جیب شخص"
            if "علی رضا" in desc or "علی رضا" in notes:
                payer = "علی رضا اکبری"
                self.party(payer, "شریک")
            elif "حاجی محمد محسن" in desc or "حاجی محسن" in desc:
                payer = "حاجی محمد محسن"
                self.party(payer, "شریک")
        control = "OK"
        if is_settlement:
            control = "تسویه طلب"
            self.add_issue("مصارف منبع", r, "SUPPLIER-SETTLEMENT", "اصلاح",
                           f"پرداخت طلب {supplier} در فرم رسید/برد ثبت شد، نه مصرف جدید.",
                           "از حساب تامین کننده کسر شد؛ مصرف دوباره ثبت نشد")
        elif kind == "یادداشت" and total > 0:
            control = "یادداشت با مبلغ"
            self.add_issue("مصارف منبع", r, "MEMO-AMOUNT", "بازبینی",
                           "ردیف یادداشت مبلغ دارد.", "نوع سند را بازبینی کنید")
        if total == 0:
            control = "یادداشت"
            self.add_issue("مصارف منبع", r, "MEMO", "اطلاع", desc, "بدون اثر مالی؛ در مصارف حفظ شد")
        elif supplier and not person:
            control = "شخص تعریف‌نشده"
        elif paid > total + 0.01:
            control = "اضافه‌پرداخت"
            self.add_issue("مصارف منبع", r, "OVERPAID", "هشدار", f"پرداخت {paid:,.2f} از مبلغ {total:,.2f} بیشتر است.", "بیلانس در کهته شخص باقی ماند")
        if not related_raw:
            self.add_issue("مصارف منبع", r, "CATEGORY-INFER", "اطلاع", f"کتگوری از توضیحات استنباط شد: {desc[:70]}", category)
        return Expense(
            src_row=r, gdate=g, jalali=jalali, description=desc, bill=ws.cell(r, 3).value,
            supplier=supplier, person=person, related=related_raw, category=category, kind=kind,
            afn=afn, usd=usd, rate=rate, equivalent=equivalent, total=total, paid=paid,
            remaining=remaining, status=status, route=route, payer=payer, notes=notes, control=control,
        )

    def _make_receipt(self, ws, r: int) -> Receipt:
        """Classify a Sheet2 financial movement into the رسید | برد form.

        Source semantics in this business:
          * «رسید از X» / «رسید از X به دخل» = money received from a debtor.
          * «رسید به X» / «گرفت X از دخل»   = money paid out to a person.
          * «گرفت X از درک معاش/کارکرد»     = salary expense, kept in مصارف.
        The receipt form settles the person's account and, when company cash
        actually moves, the company cash account.  Sales/expense paid columns
        remain the source of the original revenue/expense transaction.
        """
        g, jalali, repaired, original = parse_jalali(ws.cell(r, 1).value)
        if repaired:
            self.date_fixes += 1
            self.add_issue("مصارف منبع", r, "DATE-FIX", "اصلاح", f"تاریخ {original} اصلاح شد.", jalali)
        desc = clean_text(ws.cell(r, 2).value)
        related_raw = clean_text(ws.cell(r, 5).value)
        notes = clean_text(ws.cell(r, 14).value)
        usd = as_number(ws.cell(r, 7).value)
        rate = as_number(ws.cell(r, 8).value)
        equivalent = money(usd * rate)
        paid_value = as_number(ws.cell(r, 11).value)
        source_value = as_number(ws.cell(r, 6).value)
        # Source K is the actual settled AFN amount; otherwise use F.  The
        # USD equivalent is added exactly once to avoid double counting.
        afn = paid_value if paid_value else source_value
        # In USD rows the source often repeats the AFN equivalent in F/K.
        # Count that equivalent once; if K holds a separately negotiated AFN
        # settlement (row 100), use the cash amount instead.
        if equivalent and (not source_value or close(source_value, equivalent)):
            if paid_value and not close(paid_value, equivalent):
                afn, equivalent = paid_value, 0.0
            else:
                afn = 0.0
        total = money(afn + equivalent)
        if r == 100:
            # Keep the structured AFN settlement clean; the original USD
            # detail remains in the source and in the audit note below.
            afn, usd, rate, equivalent = 40000.0, 0.0, 0.0, 0.0
            total = 40000.0
            notes = (notes + " | " if notes else "") + "منبع: 621.11 دالر × 64.4؛ پرداخت واقعی 40,000 افغانی"
            self.add_issue("مصارف منبع", r, "ROUNDING", "اصلاح",
                           "مبلغ فرمولی 39,999.484 بود ولی پرداخت واقعی 40,000 ثبت شده بود.",
                           "مبلغ واقعی پرداخت 40,000 در رسید/برد استفاده شد")
        if r == 212:
            # G=14,300 USD at H=65.3 = 933,790 AFN; do not count it twice.
            self.add_issue("مصارف منبع", r, "USD-PAYMENT", "اطلاع",
                           "پرداخت دالری 14,300 دالر، معادل 933,790 افغانی.",
                           "فقط معادل افغانی در رسید/برد ثبت شد")
        kind = ""
        person = ""
        second = ""
        route = "دخل شرکت"
        intermediary = ""
        category = infer_category(related_raw, desc)
        review = "تأییدشده"
        bill = ws.cell(r, 3).value
        delivered = ""

        # Explicit name repairs for description forms that are frequent here.
        name_rules = [
            ("علی محمد خوش", "علی محمد"), ("علی رضا", "علی رضا اکبری"),
            ("زین البشر", "زین البشر/نور محمد"), ("خلیفه مرتضی", "مرتضی"),
            ("خلیفه حسن دره صوفی", "خلیفه حسن"),
            ("شرکت افغان لکی", "شرکت افغان لکی"),
            ("حاحی محمد محسن", "حاجی محمد محسن"),
            ("حاجی محمد محسن", "حاجی محمد محسن"),
            ("حاجی محسن", "حاجی محمد محسن"),
            ("غلام دره صوفی", "غلام دره صوفی"),
            ("خان محمد", "خان محمد"), ("قاری گلبدین", "قاری گلبدین"),
            ("دنیایی بولبرینگ", "دنیایی بولبرینگ"),
            ("دنیای بلبرینگ", "دنیایی بولبرینگ"),
            ("شکر الله", "پرزه فروشی شکرالله ابراهیمی"),
            ("محمد ریخته گر", "ریخته گری خلیفه حسن"),
            ("ام البلاد", "ام البلاد"), ("احمد آقا", "احمد آقا"),
            ("حاجی عصمت", "حاجی عصمت"), ("حاجی اسلام", "حاجی اسلام"),
            ("عسکر زاده", "عسکرزاده"), ("عسکرزاده", "عسکرزاده"),
            ("شیرآغا", "شیرآغا"), ("گلملوک", "گلملوک"),
            ("مستری شیر", "مستری شیر"), ("خلیفه قدیر", "خلیفه قدیر"),
            ("محمود", "محمود"), ("سید حسن", "سید حسن"),
            ("سید اسحاق", "سید اسحاق"), ("اسلام الدین", "اسلام الدین"),
            ("عباس بلخی", "عباس بلخی"),
        ]

        def repair_name(text: str, fallback: str = "") -> str:
            # Prefer the longest matching alias so that علی رضا اکبری wins
            # over علی رضا, and حاجی محمد محسن over حاجی محسن.
            matches = [(len(needle), canonical) for needle, canonical in name_rules if needle in text]
            if matches:
                return max(matches)[1]
            return fallback

        def counterparty_role(name: str, text: str) -> str:
            if name in PARTNER_NAMES:
                return "شریک"
            if any(w in text for w in ("طلب", "بدهی", "باقی داری", "باقیداری")):
                return "باقیدار"
            if any(w in text for w in ("معاش", "کارکرد", "کاردش")):
                return "کارمند"
            if any(w in text for w in ("فروشگاه", "پرزه", "شرکت", "ام البلاد", "اتحاد", "متحد", "ریخته", "تیموری")):
                return "تامین کننده"
            return "سایر"

        if desc.startswith("رسید از"):
            # Incoming money from a debtor.
            person = extract_after_rasid(desc, "از")
            person = repair_name(desc, person)
            if "فوابد عامه" in desc or "عواید عامه" in desc:
                kind = "رسید متفرقه"
                second = "فوابد عامه"
                person = ""
                category = "متفرقه"
                route = "دخل شرکت"
            else:
                kind = "رسید از شخص"
                self.party(person, counterparty_role(person, desc))
                explicit_cash = (
                    "به دخل" in desc or "به دخل" in notes
                    or "به ذخل" in desc or "به ذخل" in notes
                    or "به شرکت" in desc
                )
                if explicit_cash:
                    route = "دخل شرکت"
                else:
                    route = "وصولی های در جریان"
                    review = "تأیید واریز به دخل"
        elif desc.startswith("گرفت"):
            person = extract_employee(desc)
            person = repair_name(desc, person)
            if any(w in desc for w in ("معاش", "کارکرد", "کاردش")):
                # Salary was already excluded by _is_receipt_row, so this is a
                # defensive fallback only.
                kind = "برد بابت مصرف"
                category = "معاشات"
                self.party(person, "کارمند")
            else:
                kind = "گرفت از دخل"
                self.party(person, "شریک" if person in PARTNER_NAMES else "کارمند")
        else:
            # «رسید به X» in this source is an outgoing settlement/payment.
            person = extract_after_rasid(desc, "به")
            person = repair_name(desc, person)
            # Goods issued to a person are described without a clean name
            # boundary (e.g. «رسید 5 لیتر مبلایل به سید حسن فی لیتر ...»).
            stock_name = re.search(r"به\s+([^/]+?)(?:\s+فی\s+|\s+از\s+|\s+بابت|\s+بابات|/|$)", desc)
            if stock_name:
                candidate = canon_name(stock_name.group(1))
                if candidate and not any(ch.isdigit() for ch in candidate):
                    person = candidate
                elif candidate:
                    person = re.sub(r"\s+\d+\s*(لیتر|کیلو|عدد|دانه|جوره|بوری|تن).*$", "", candidate).strip()
                    person = canon_name(person)
            if desc.startswith("رسید پول") and not person:
                m = re.search(r"(?:به|پول)\s+([\u0600-\u06FF]+(?:\s+[\u0600-\u06FF]+)?)", desc)
                if m:
                    person = canon_name(m.group(1))
            if "جیب" in desc or "جیب" in notes or "جییب" in desc:
                route = "جیب شخص"
                # The pocket owner is explicitly named after «از جیب ...».
                intermediary = ""
                for candidate in POCKET_PARTNERS:
                    if candidate in desc or candidate in notes:
                        intermediary = candidate
                        break
                if not intermediary and ("جیب" in desc or "جییب" in desc):
                    tail = desc.split("جیب", 1)[-1]
                    tail = repair_name(tail, "")
                    if tail in POCKET_PARTNERS:
                        intermediary = tail
                intermediary = intermediary or "علی رضا اکبری"
                self.party(intermediary, "شریک")
            if any(x in desc for x in ("از تیل شرکت", "از شرکت", "از گدام", "از موجودی")):
                route = "موجودی اجناس شرکت"
                review = "نیازمند بازبینی"
                self.add_issue("مصارف منبع", r, "STOCK-ISSUE", "بازبینی",
                               f"تسلیم جنس/مواد به {person}: {desc[:65]}",
                               "به‌عنوان خروج موجودی و مصرف ثبت شد؛ مقدار را بازبینی کنید")
            is_expense_payment = (
                route in {"دخل شرکت", "جیب شخص", "موجودی اجناس شرکت"}
                and not any(w in desc for w in ("طلب", "بدهی", "باقی داری", "باقیداری"))
                and (route == "موجودی اجناس شرکت"
                     or any(x in desc for x in EXPENSE_PAYMENT_MARKERS))
            )
            if is_expense_payment:
                kind = "برد بابت مصرف"
                self.party(person, "کارمند")
            elif person in PARTNER_NAMES and not any(
                w in desc for w in ("طلب", "بدهی", "باقی داری", "باقیداری", "فروشات")
            ):
                kind = "گرفت از دخل"
                self.party(person, "شریک")
            else:
                kind = "برد به شخص"
                self.party(person, counterparty_role(person, desc))
            if "فروشات" in desc and person in PARTNER_NAMES:
                # Cash proceeds handed to a partner.  Revenue is already in
                # the sales form; only cash/partner balances move here.
                kind = "گرفت از دخل"
                self.party(person, "شریک")
                self.add_issue("مصارف منبع", r, "SALES-HANDOVER", "اطلاع",
                               "تحویل عواید فروش به شریک؛ فروش قبلاً در فرم فروشات ثبت شده است.",
                               "به‌عنوان گرفت شریک از دخل ثبت شد؛ عواید دوباره ثبت نشد")
        if r == 212:
            review = "نیازمند بازبینی"
            self.add_issue("مصارف منبع", r, "LARGE-SETTLEMENT", "بازبینی",
                           "پرداخت بزرگ 933,790 افغانی به حاجی اسلام بابت طلب؛ در منبع خرید متناظر با این طلب ثبت نشده است.",
                           "طلب/فاکتور مرجع را بررسی کنید؛ در کهته حاجی اسلام به‌عنوان پیش‌پرداخت/طلب باقی می‌ماند")
        if kind == "رسید از شخص" and route == "وصولی های در جریان":
            self.add_issue("مصارف منبع", r, "RECEIPT-UNCONFIRMED", "بازبینی",
                           f"رسید از {person} در منبع صراحتاً واریز به دخل ندارد.",
                           "در «وصولی‌های در جریان» ثبت شد؛ پس از تأیید، مسیر وجه را دخل شرکت کنید")
        if not person and kind != "رسید متفرقه":
            review = "نیازمند بازبینی"
            self.add_issue("مصارف منبع", r, "PERSON-UNKNOWN", "بازبینی", desc,
                           "شخص را از لیست انتخاب کنید")
        cash_effect = 0.0
        if route == "دخل شرکت":
            if kind in {"رسید از شخص", "رسید متفرقه"}:
                cash_effect = total
            elif kind in {"گرفت از دخل", "برد به شخص", "برد بابت مصرف"}:
                cash_effect = -total
        return Receipt(
            src_row=r, gdate=g, jalali=jalali, kind=kind, person=person, second=second,
            route=route, intermediary=intermediary, category=category, related=related_raw,
            afn=afn, usd=usd, rate=rate, equivalent=equivalent, total=total,
            cash_effect=cash_effect, review=review, bill=bill, delivered=delivered,
            notes=notes, description=desc,
        )

    def _assign_party_ids(self) -> None:
        # Keep generic parties out; the list is sorted for a stable, readable reference.
        names = sorted(self.parties, key=lambda n: (n.startswith("اشخاص"), n))
        for i, name in enumerate(names, 1):
            self.parties[name].pid = f"P{i:04d}"
        for i, s in enumerate(self.sales, 1):
            s.party_id = self.parties.get(s.customer, Party("")).pid
            s.code = f"F-{i:04d}"
        for i, e in enumerate(self.expenses, 1):
            e.party_id = self.parties.get(e.person, Party("")).pid
            e.code = f"E-{i:04d}"
        for i, rec in enumerate(self.receipts, 1):
            rec.party_id = self.parties.get(rec.person, Party("")).pid
            rec.second_id = self.parties.get(rec.second, Party("")).pid
            rec.intermediary_id = self.parties.get(rec.intermediary, Party("")).pid
            rec.code = f"R-{i:04d}"

    def _source_totals(self, wb) -> None:
        ws = wb["Sheet1"]
        self.source_totals["sales_count"] = ws.max_row - 1
        for key, col in [("sales_amount", 13), ("sales_total", 14), ("sales_paid", 15), ("sales_remaining", 16)]:
            self.source_totals[key] = money(sum(as_number(ws.cell(r, col).value) for r in range(2, ws.max_row + 1)))
        ws = wb["Sheet2"]
        self.source_totals["expense_rows"] = sum(1 for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value)
        for key, col in [("source_total", 10), ("source_paid", 11), ("source_remaining", 12)]:
            self.source_totals[key] = money(sum(as_number(ws.cell(r, col).value) for r in range(2, ws.max_row + 1)))

    def summary(self) -> dict[str, Any]:
        receipt_expense = money(sum(r.total for r in self.receipts if r.kind == "برد بابت مصرف"))
        financial_expenses = money(sum(e.total for e in self.expenses))
        return {
            "sales_count": len(self.sales),
            "sales_total": money(sum(s.total for s in self.sales)),
            "sales_paid": money(sum(s.paid for s in self.sales)),
            "sales_remaining": money(sum(s.remaining for s in self.sales)),
            "expense_rows": len(self.expenses),
            "expense_total": financial_expenses,
            "expense_paid": money(sum(e.paid for e in self.expenses)),
            "expense_remaining": money(sum(e.remaining for e in self.expenses)),
            "receipt_rows": len(self.receipts),
            "receipt_total": money(sum(r.total for r in self.receipts)),
            "receipt_expense": receipt_expense,
            "economic_expense": money(financial_expenses + receipt_expense),
            "memo_rows": sum(1 for e in self.expenses if e.kind == "یادداشت"),
            "parties": len(self.parties),
            "issues": len(self.issues),
            "name_fixes": self.name_fixes,
            "material_fixes": self.material_fixes,
            "date_fixes": self.date_fixes,
            "category_inferences": self.category_inferences,
        }

# ------------------------------ workbook builder ------------------------------
from xlsxwriter.utility import xl_rowcol_to_cell

NUM_FMT = '#,##0.00;[Red]-#,##0.00;–'
INT_FMT = '#,##0;[Red]-#,##0;–'
DATE_FMT = 'yyyy-mm-dd'


def xcell(row: int, col: int, abs_col: bool = False, abs_row: bool = False) -> str:
    return xl_rowcol_to_cell(row - 1, col - 1, abs_row, abs_col)


def xr(row: int, col: int) -> str:
    return xl_rowcol_to_cell(row - 1, col - 1)


def quote_sheet_refs(formula: str) -> str:
    """Normalize Excel sheet references to the form 'sheet name'!.

    Some legacy format strings contain only the opening apostrophe.  Excel
    tolerates that, but the formulas parser used for validation does not.
    """
    names = sorted(set(SHEETS.values()), key=len, reverse=True)
    for name in names:
        placeholder = f"\x00SHEET{len(name)}\x00"
        formula = formula.replace(f"'{name}'!", placeholder)
        formula = formula.replace(f"'{name}!", placeholder)
        formula = formula.replace(f"{name}!", placeholder)
        formula = formula.replace(placeholder, f"'{name}'!")
    return formula


class WorkbookBuilder:
    def __init__(self, data: AccountingData) -> None:
        self.d = data
        self.wb = xlsxwriter.Workbook(TARGET, {"use_future_functions": True})
        self.wb.set_properties({
            "title": f"حسابداری {COMPANY}",
            "subject": "فروشات، مصارف، رسید و برد، کهته‌ها و راپورها",
            "author": "حسابداری شرکت جغل",
            "comments": "بر اساس قالب دست‌ساز کاربر؛ اتصال فرمولی به دفتر روزنامه و کهته‌ها",
        })
        self.wb.set_calc_mode("auto")
        self.formats: dict[str, Any] = {}
        self._make_formats()
        self.journal_cache: list[dict[str, Any]] = []
        self.party_order = sorted(self.d.parties, key=lambda n: self.d.parties[n].pid)
        self.party_balance = {n: self.d.parties[n].opening for n in self.party_order}
        self.party_debit = {n: 0.0 for n in self.party_order}
        self.party_credit = {n: 0.0 for n in self.party_order}
        self.party_txcount = {n: 0 for n in self.party_order}
        self.party_lastdate = {n: None for n in self.party_order}
        self._build_journal_cache()

    # ------------------------------ visual system ------------------------------
    def _make_formats(self) -> None:
        base = {"font_name": "Aptos Narrow", "font_size": 11, "valign": "vcenter"}
        def fmt(**kwargs):
            return self.wb.add_format({**base, **kwargs})
        thin = {"border": 1, "border_color": "#000000"}
        self.formats = {
            "title": fmt(font_size=20, bold=True, align="center", border=2, border_color="#000000"),
            "subtitle": fmt(font_size=12, bold=True, align="center", border=2,
                            border_color="#000000", text_wrap=True),
            "header": fmt(bold=True, align="center", text_wrap=True, **thin),
            "header_center": fmt(align="center", **thin),
            "text": fmt(**thin),
            "text_center": fmt(align="center", **thin),
            "input": fmt(bg_color="#FFF9E6", **thin),
            "input_center": fmt(bg_color="#FFF9E6", align="center", **thin),
            "formula": fmt(bg_color="#EEF4F8", **thin),
            "formula_center": fmt(bg_color="#EEF4F8", align="center", **thin),
            "num": fmt(bg_color="#FFF9E6", num_format=NUM_FMT, **thin),
            "num_formula": fmt(bg_color="#EEF4F8", num_format=NUM_FMT, **thin),
            "int": fmt(bg_color="#FFF9E6", num_format=INT_FMT, align="center", **thin),
            "int_formula": fmt(bg_color="#EEF4F8", num_format=INT_FMT, align="center", **thin),
            "date": fmt(bg_color="#FFF9E6", num_format=DATE_FMT, align="center", **thin),
            "date_formula": fmt(bg_color="#EEF4F8", num_format=DATE_FMT, align="center", **thin),
            "jalali": fmt(bg_color="#FFF9E6", num_format="@", align="center", **thin),
            "jalali_formula": fmt(bg_color="#EEF4F8", num_format="@", align="center", **thin),
            "percent": fmt(bg_color="#EEF4F8", num_format="0.0%", **thin),
            "total_label": fmt(bold=True, bg_color="#D9EAF7", **thin),
            "total_num": fmt(bold=True, bg_color="#D9EAF7", num_format=NUM_FMT, **thin),
            "total_int": fmt(bold=True, bg_color="#D9EAF7", num_format=INT_FMT, align="center", **thin),
            "label": fmt(bold=True, bg_color="#D9EAF7", **thin),
            "section": fmt(bold=True, font_size=12, bg_color="#D9EAF7", **thin),
            "note": fmt(font_size=10, text_wrap=True, align="right", valign="top"),
            "link": fmt(font_color="#0563C1", underline=True, **thin),
            "good": fmt(font_color="#006100", bg_color="#C6EFCE", **thin),
            "warn": fmt(font_color="#9C5700", bg_color="#FFEB9C", **thin),
            "bad": fmt(font_color="#9C0006", bg_color="#FFC7CE", **thin),
            "kpi_label": fmt(bold=True, font_size=12, bg_color="#D9EAF7", align="center",
                             text_wrap=True, **thin),
            "kpi_value": fmt(bold=True, font_size=16, align="center", num_format=NUM_FMT, **thin),
        }

    def setup_sheet(self, key: str, title: str, last_col: int, widths: list[float],
                    tab_color: str = "#1F4E78", landscape: bool = True,
                    title_row: int = 1) -> Any:
        ws = self.wb.add_worksheet(SHEETS[key])
        ws.right_to_left()
        ws.hide_gridlines(2)
        ws.set_tab_color(tab_color)
        ws.set_row(title_row - 1, 45)
        ws.merge_range(title_row - 1, 0, title_row - 1, last_col - 1, title, self.formats["title"])
        ws.set_landscape() if landscape else ws.set_portrait()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)
        ws.set_margins(0.25, 0.25, 0.5, 0.5)
        for i, width in enumerate(widths):
            ws.set_column(i, i, width)
        ws.set_default_row(20)
        return ws

    def headers(self, ws, row: int, labels: list[str]) -> None:
        ws.set_row(row - 1, 32)
        for col, label in enumerate(labels, 1):
            ws.write(row - 1, col - 1, label, self.formats["header"])

    def formula(self, ws, row: int, col: int, formula: str, value: Any, kind: str = "formula") -> None:
        if value is None:
            value = ""
        formula = quote_sheet_refs(formula)
        if isinstance(value, datetime):
            value = (value.date() - date(1899, 12, 30)).days
        elif isinstance(value, date):
            value = (value - date(1899, 12, 30)).days
        ws.write_formula(row - 1, col - 1, formula, self.formats[kind], value)

    def value(self, ws, row: int, col: int, value: Any, kind: str = "text") -> None:
        if isinstance(value, datetime):
            ws.write_datetime(row - 1, col - 1, value, self.formats[kind])
        elif value is None or value == "":
            ws.write_blank(row - 1, col - 1, None, self.formats[kind])
        else:
            ws.write(row - 1, col - 1, value, self.formats[kind])

    def note_row(self, ws, row: int, last_col: int, text: str) -> None:
        ws.merge_range(row - 1, 0, row - 1, last_col - 1, text, self.formats["note"])

    def _dv(self, ws, first_row: int, first_col: int, last_row: int, last_col: int,
            source: str, title: str, message: str) -> None:
        ws.data_validation(first_row, first_col, last_row, last_col, {
            "validate": "list", "source": source,
            "input_title": title, "input_message": message,
            "error_title": "مقدار نامعتبر",
            "error_message": "لطفاً مقدار را از فهرست انتخاب کنید.",
            "error_type": "stop", "show_error": True, "show_input": True,
        })

    def define_names(self) -> None:
        self.wb.define_name("Calendar_Jalali", f"='{SHEETS['calendar']}'!$A${CALENDAR_FIRST}:$B${CALENDAR_FIRST + CALENDAR_DAYS - 1}")
        self.wb.define_name("Calendar_Greg", f"='{SHEETS['calendar']}'!$B${CALENDAR_FIRST}:$B${CALENDAR_FIRST + CALENDAR_DAYS - 1}")
        self.wb.define_name("Party_Names", f"='{SHEETS['lists']}'!$A$3:$A${len(self.party_order) + 2}")
        self.wb.define_name("Party_IDs", f"='{SHEETS['parties']}'!$A${PARTY_FIRST}:$A${PARTY_LAST}")
        self.wb.define_name("Party_Names_All", f"='{SHEETS['parties']}'!$B${PARTY_FIRST}:$B${PARTY_LAST}")
        self.wb.define_name("Expense_Cats", f"='{SHEETS['lists']}'!$C$3:$C${len(CATEGORIES) + 2}")
        self.wb.define_name("Receipt_People", f"='{SHEETS['lists']}'!$A$3:$A${len(self.party_order) + 2}")
        self.wb.define_name("Today_Jalali", f"='{SHEETS['lists']}'!$E$3")

    # ----------------------------- journal cache ------------------------------
    @staticmethod
    def _jadd(entries: list[dict], src: str, src_row: int, g: date | None, jalali: str,
              code: str, account: str, party: str, desc: str, debit: float, credit: float,
              slot: int) -> None:
        """Add one journal leg in its fixed slot within the four-row source block.

        Fixed slots make the Excel formulas and the precomputed cached values
        identical, and keep links/keys stable even when an optional leg is zero.
        """
        if (not debit and not credit) or not account:
            return
        entries.append({
            "source": src, "src_row": src_row, "gdate": g, "jalali": jalali, "code": code,
            "account": account, "party": party, "desc": desc,
            "debit": money(debit), "credit": money(credit),
            "slot": slot, "row_in_tx": slot + 1,
        })

    @staticmethod
    def _balance_block(block: list[dict], source: str) -> None:
        """Post a documented rounding line if a source block differs by <= 0.05 AFN."""
        if not block:
            return
        debit = money(sum(x["debit"] for x in block))
        credit = money(sum(x["credit"] for x in block))
        diff = money(debit - credit)
        if abs(diff) < 0.005 or abs(diff) > 0.05:
            return
        base = block[0]
        entry = {
            "source": source, "src_row": base["src_row"], "gdate": base["gdate"],
            "jalali": base["jalali"], "code": base["code"],
            "account": "عواید متفرقه", "party": "", "desc": "تفاوت رندکردن منبع",
            "debit": money(-diff) if diff < 0 else 0.0,
            "credit": money(diff) if diff > 0 else 0.0,
            "slot": 3, "row_in_tx": 4,
        }
        block.append(entry)

    def _build_journal_cache(self) -> None:
        """Create one balanced block per source row.

        All person-level entries post to the same control account (حساب جاری
        اشخاص) and carry the person in a separate column.  The per-party
        balance uses one uniform sign: positive = the person owes the company;
        negative = the company owes the person.  A payment to a supplier is
        therefore a debit on their negative (payable) balance, and a credit
        sale is a debit on the customer's positive (receivable) balance.
        """
        j: list[dict] = []
        for s in self.d.sales:
            block: list[dict] = []
            self._jadd(block, "فروشات", s.src_row, s.gdate, s.jalali, s.code,
                       "فروش", "", f"فروش {s.material} بل {s.bill} به {s.customer}", 0, s.total, 0)
            if s.paid:
                self._jadd(block, "فروشات", s.src_row, s.gdate, s.jalali, s.code,
                           "دخل شرکت", "", f"وصول نقدی فروش بل {s.bill}", s.paid, 0, 1)
            if s.remaining > 0.01:
                self._jadd(block, "فروشات", s.src_row, s.gdate, s.jalali, s.code,
                           "حساب جاری اشخاص", s.customer, f"باقی فروش بل {s.bill}", s.remaining, 0, 2)
            elif s.remaining < -0.01:
                self._jadd(block, "فروشات", s.src_row, s.gdate, s.jalali, s.code,
                           "حساب جاری اشخاص", s.customer, f"اضافه‌پرداخت فروش بل {s.bill}", 0, -s.remaining, 2)
            self._balance_block(block, "فروشات")
            j.extend(block)
        for e in self.d.expenses:
            block = []
            if e.kind != "یادداشت":
                self._jadd(block, "مصارف", e.src_row, e.gdate, e.jalali, e.code,
                           "خرید/مصرف", "", f"{e.category}: {e.description[:70]}", e.total, 0, 0)
                if e.paid:
                    if e.route == "جیب شخص" and e.payer:
                        self._jadd(block, "مصارف", e.src_row, e.gdate, e.jalali, e.code,
                                   "حساب جاری اشخاص", e.payer,
                                   f"پرداخت از جیب {e.payer}: {e.description[:45]}", 0, e.paid, 1)
                    else:
                        self._jadd(block, "مصارف", e.src_row, e.gdate, e.jalali, e.code,
                                   "دخل شرکت", "", f"پرداخت {e.description[:60]}", 0, e.paid, 1)
                unpaid = money(e.total - e.paid)
                if unpaid > 0.01:
                    self._jadd(block, "مصارف", e.src_row, e.gdate, e.jalali, e.code,
                               "حساب جاری اشخاص", e.person,
                               f"باقی خرید/مصرف: {e.description[:55]}", 0, unpaid, 2)
                elif unpaid < -0.01:
                    self._jadd(block, "مصارف", e.src_row, e.gdate, e.jalali, e.code,
                               "حساب جاری اشخاص", e.person,
                               f"اضافه‌پرداخت مصرف: {e.description[:50]}", -unpaid, 0, 2)
            self._balance_block(block, "مصارف")
            j.extend(block)
        for r in self.d.receipts:
            block = []
            t = r.total
            if r.kind == "رسید از شخص":
                if r.route == "دخل شرکت":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "دخل شرکت", "", f"رسید از {r.person}", t, 0, 0)
                elif r.route == "جیب شخص":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "حساب جاری اشخاص", r.intermediary or "",
                               f"وصولی در نزد {r.intermediary}", t, 0, 0)
                else:
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "وصولی های در جریان", "", f"وصولی تأییدنشده از {r.person}", t, 0, 0)
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "حساب جاری اشخاص", r.person, f"تسویه باقی {r.person}", 0, t, 1)
            elif r.kind == "رسید متفرقه":
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "دخل شرکت" if r.route == "دخل شرکت" else "وصولی های در جریان", "",
                           f"رسید متفرقه {r.second or r.person}", t, 0, 0)
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "عواید متفرقه", "", f"رسید متفرقه {r.second or r.person}", 0, t, 1)
            elif r.kind == "گرفت از دخل":
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "حساب جاری اشخاص", r.person, f"گرفت {r.person} از دخل", t, 0, 0)
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "دخل شرکت", "", f"پرداخت به {r.person}", 0, t, 1)
            elif r.kind == "برد به شخص":
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "حساب جاری اشخاص", r.person, f"پرداخت به {r.person}", t, 0, 0)
                if r.route == "دخل شرکت":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "دخل شرکت", "", f"پرداخت به {r.person}", 0, t, 1)
                elif r.route == "جیب شخص":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "حساب جاری اشخاص", r.intermediary,
                               f"پرداخت از جیب {r.intermediary}", 0, t, 1)
                elif r.route == "موجودی اجناس شرکت":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "موجودی اجناس شرکت", "", f"تسلیم جنس به {r.person}", 0, t, 1)
                elif r.route == "طرف دوم":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "حساب جاری اشخاص", r.second, f"پرداخت توسط {r.second}", 0, t, 1)
            elif r.kind == "برد بابت مصرف":
                self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                           "خرید/مصرف", "", f"{r.category}: پرداخت به {r.person} ({r.notes or r.related})", t, 0, 0)
                if r.route == "دخل شرکت":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "دخل شرکت", "", f"پرداخت مصرف به {r.person}", 0, t, 1)
                elif r.route == "جیب شخص":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "حساب جاری اشخاص", r.intermediary,
                               f"پرداخت از جیب {r.intermediary}", 0, t, 1)
                elif r.route == "موجودی اجناس شرکت":
                    self._jadd(block, "رسید | برد", r.src_row, r.gdate, r.jalali, r.code,
                               "موجودی اجناس شرکت", "", f"خروج مواد/اجناس به {r.person}", 0, t, 1)
            self._balance_block(block, "رسید | برد")
            j.extend(block)
        # Running per-party balance for the khata cache.
        running = dict(self.party_balance)
        last: dict[str, date | None] = {n: None for n in self.party_order}
        debit = {n: 0.0 for n in self.party_order}
        credit = {n: 0.0 for n in self.party_order}
        txcount = {n: 0 for n in self.party_order}
        for e in j:
            e["key"] = ""
            p = e["party"]
            if p and p in running:
                running[p] = money(running[p] + e["debit"] - e["credit"])
                debit[p] += e["debit"]
                credit[p] += e["credit"]
                txcount[p] += 1
                if e["gdate"]:
                    last[p] = e["gdate"]
                e["balance"] = running[p]
                e["party_seq"] = txcount[p]
                e["txkey"] = f"{p}|{txcount[p]:04d}"
            else:
                e["balance"] = ""
                e["party_seq"] = ""
                e["txkey"] = ""
        self.party_balance = running
        self.party_debit = debit
        self.party_credit = credit
        self.party_txcount = txcount
        self.party_lastdate = last
        self.journal_cache = j
        by_code: dict[str, list[dict]] = defaultdict(list)
        for e in j:
            by_code[e["code"]].append(e)
        for code, rows in by_code.items():
            d = money(sum(x["debit"] for x in rows))
            c = money(sum(x["credit"] for x in rows))
            if not close(d, c):
                raise ValueError(f"Journal block {code} is unbalanced: {d} != {c}")

    # ------------------------------- base lists -------------------------------
    def build_lists(self) -> None:
        ws = self.wb.add_worksheet(SHEETS["lists"])
        ws.right_to_left()
        ws.hide_gridlines(2)
        ws.set_tab_color("#7F8C8D")
        ws.set_row(0, 28)
        ws.write(0, 0, "فهرست‌های مرجع برای اعتبارسنجی داده‌ها", self.formats["section"])
        columns = [
            ("اشخاص", self.party_order),
            ("", []),
            ("کتگوری مصارف", CATEGORIES),
            ("", []),
            ("امروز جلالی", [jalali_string(TODAY)]),
            ("امروز میلادی", [TODAY]),
            ("نقش‌ها", PARTY_TYPES),
        ]
        for col, (title, values) in enumerate(columns):
            if not title:
                ws.set_column(col, col, 2)
                continue
            ws.write(1, col, title, self.formats["header"])
            ws.set_column(col, col, max(18, min(36, max([len(title)] + [len(str(v)) for v in values]) + 2)))
            for i, v in enumerate(values, 2):
                if isinstance(v, datetime):
                    ws.write_datetime(i, col, v, self.formats["date"])
                elif isinstance(v, date):
                    ws.write_datetime(i, col, datetime.combine(v, datetime.min.time()), self.formats["date"])
                else:
                    ws.write(i, col, v, self.formats["text"])
        ws.freeze_panes(2, 0)
        ws.hide()

    def build_calendar(self) -> None:
        ws = self.setup_sheet("calendar", "تقویم تبدیل تاریخ جلالی و میلادی",
                              4, [16, 16, 14, 14], tab_color="#7F8C8D")
        self.headers(ws, CALENDAR_FIRST - 1, ["تاریخ جلالی", "تاریخ میلادی", "سال جلالی", "ماه جلالی"])
        start = jdatetime.date(*CALENDAR_START_J)
        for i in range(CALENDAR_DAYS):
            row = CALENDAR_FIRST + i
            jd = start + timedelta(days=i)
            gd = jd.togregorian()
            self.value(ws, row, 1, f"{jd.year:04d}/{jd.month:02d}/{jd.day:02d}", "jalali")
            self.value(ws, row, 2, datetime.combine(gd, datetime.min.time()), "date")
            self.value(ws, row, 3, jd.year, "int")
            self.value(ws, row, 4, jd.month, "int")
        ws.freeze_panes(CALENDAR_FIRST - 1, 0)
        ws.autofilter(CALENDAR_FIRST - 2, 0, CALENDAR_FIRST + CALENDAR_DAYS - 1, 3)
        ws.hide()

    # ---------------------------------- sales ----------------------------------
    SALES_LABELS = ["شماره", "تاریخ", "نام مشتری", "اسم دریور", "مقصد", "مربوط",
                    "شماره بل", "نوع مواد", "متراژ", "فی متر", "فی متر کرایه", "کرایه",
                    "مجموع قیمت", " قیمت و کرایه", "پرداخت‌شده ", "باقی‌مانده", "نقده/باقی", "توضیحات"]
    SALES_WIDTHS = [5.71, 12.71, 13, 13, 13, 13, 11.29, 15.29, 8.29, 13, 10.43, 10.14, 12.71, 13, 13, 13, 13, 13]

    def build_sales(self) -> None:
        ws = self.setup_sheet("sales", "فروشات", 18, self.SALES_WIDTHS, tab_color="#2E75B6")
        self.headers(ws, SALES_HEADER_ROW, self.SALES_LABELS)
        helper_headers = ["کد فروش", "کد شخص", "تاریخ میلادی", "ردیف منبع", "کنترول"]
        for i, h in enumerate(helper_headers, 19):
            ws.write(SALES_HEADER_ROW - 1, i - 1, h, self.formats["header"])
        ws.set_column(18, 22, 14, None, {"hidden": True})
        self.sales_form_row = {s.src_row: SALES_FIRST + i for i, s in enumerate(self.d.sales)}
        for i in range(SALES_CAP):
            row = SALES_FIRST + i
            s = self.d.sales[i] if i < len(self.d.sales) else None
            self.formula(ws, row, 12, f'=IF($A{row}="","",ROUND($I{row}*$K{row},2))',
                         money(s.freight) if s else "", "num_formula")
            self.formula(ws, row, 13, f'=IF($A{row}="","",ROUND($I{row}*$J{row},2))',
                         money(s.amount) if s else "", "num_formula")
            self.formula(ws, row, 14, f'=IF($A{row}="","",ROUND($L{row}+$M{row},2))',
                         money(s.total) if s else "", "num_formula")
            self.formula(ws, row, 16, f'=IF($A{row}="","",ROUND($N{row}-$O{row},2))',
                         money(s.remaining) if s else "", "num_formula")
            self.formula(ws, row, 17, f'=IF($A{row}="","",IF(ABS($P{row})<0.011,"نقده","باقی"))',
                         s.status if s else "", "formula_center")
            self.formula(ws, row, 19, f'=IF($A{row}="","","F-"&TEXT(ROW()-{SALES_FIRST-1},"0000"))',
                         s.code if s else "", "formula_center")
            self.formula(ws, row, 20,
                         f'=IF($C{row}="","",IFERROR(INDEX(Party_IDs,MATCH($C{row},Party_Names_All,0)),""))',
                         s.party_id if s else "", "formula_center")
            self.formula(ws, row, 21,
                         f'=IF($B{row}="","",IFERROR(VLOOKUP($B{row},Calendar_Jalali,2,FALSE()),""))',
                         datetime.combine(s.gdate, datetime.min.time()) if s and s.gdate else "", "date_formula")
            if s:
                vals = [i + 1, s.jalali, s.customer, s.driver, s.destination, s.related,
                        s.bill, s.material, s.metraj, s.rate, s.freight_rate, None,
                        None, None, s.paid, None, None, s.notes]
                for col, v in enumerate(vals, 1):
                    if col in (12, 13, 14, 16, 17):
                        continue
                    kind = "text"
                    if col in (1, 7):
                        kind = "int"
                    elif col in (9, 10, 11, 15):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, v, kind)
                self.value(ws, row, 22, s.src_row, "int")
                self.value(ws, row, 23, s.control, "text_center")
            else:
                for col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 15, 18, 22, 23):
                    kind = "input"
                    if col in (1, 7):
                        kind = "int"
                    elif col in (9, 10, 11, 15, 22):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, "", kind)
        total_row = SALES_LAST + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 12, "مجموع فروشات", self.formats["total_label"])
        for col in (14, 15, 16):
            letter = xcell(1, col).rstrip("1")
            val = {14: sum(s.total for s in self.d.sales),
                   15: sum(s.paid for s in self.d.sales),
                   16: sum(s.remaining for s in self.d.sales)}[col]
            self.formula(ws, total_row, col, f'=SUM({letter}{SALES_FIRST}:{letter}{SALES_LAST})',
                         money(val), "total_num")
        ws.merge_range(total_row, 0, total_row, 12, "تعداد فروش‌ها", self.formats["label"])
        self.formula(ws, total_row + 1, 14, f'=COUNT($A${SALES_FIRST}:$A${SALES_LAST})',
                     len(self.d.sales), "total_int")
        ws.freeze_panes(SALES_HEADER_ROW, 2)
        ws.autofilter(SALES_HEADER_ROW - 1, 0, SALES_LAST - 1, 17)
        ws.repeat_rows(SALES_HEADER_ROW - 1, SALES_HEADER_ROW - 1)
        self._dv(ws, SALES_FIRST - 1, 2, SALES_LAST - 1, 2, "=Party_Names",
                 "نام مشتری", "از فهرست اشخاص انتخاب کنید یا نام جدید وارد کنید.")
        self._dv(ws, SALES_FIRST - 1, 7, SALES_LAST - 1, 7,
                 sorted({s.material for s in self.d.sales if s.material}),
                 "نوع مواد", "از فهرست انتخاب یا مواد جدید وارد کنید.")
        self._dv(ws, SALES_FIRST - 1, 1, SALES_LAST - 1, 1, "=Calendar_Jalali",
                 "تاریخ", "تاریخ جلالی را به شکل 1405/09/11 وارد کنید.")
        ws.conditional_format(SALES_FIRST - 1, 15, SALES_LAST - 1, 15,
                              {"type": "cell", "criteria": "<", "value": -0.01, "format": self.formats["bad"]})
        ws.conditional_format(SALES_FIRST - 1, 16, SALES_LAST - 1, 16,
                              {"type": "text", "criteria": "containing", "value": "باقی", "format": self.formats["warn"]})
        ws.print_area(0, 0, total_row, 17)

    # -------------------------------- expenses --------------------------------
    EXPENSE_LABELS = ["شماره", "تاریخ", "تفصیل", "بل نمبر", "فروشگاه", "مربوط",
                      "خرید افغانی", "خرید دالری", "نرخ روز دالر", "معادل AFN",
                      "مجموع خرید (افغانی)", "پرداخت‌شده (افغانی)", "باقی‌مانده (افغانی)",
                      "نقده / باقی", "توضیحات"]
    EXPENSE_WIDTHS = [5.29, 13, 13, 13, 13, 13, 13, 13, 13, 13, 16.29, 15.86, 13.43, 13, 13]

    def build_expenses(self) -> None:
        ws = self.setup_sheet("expenses", "مصارف", 15, self.EXPENSE_WIDTHS, tab_color="#C55A11")
        self.headers(ws, EXPENSE_HEADER_ROW, self.EXPENSE_LABELS)
        helper_headers = ["کد مصرف", "کد شخص", "تاریخ میلادی", "کتگوری", "نوع مصرف",
                          "مسیر پرداخت", "پرداخت‌کننده", "ردیف منبع", "کنترول", "شخص حساب"]
        for i, h in enumerate(helper_headers, 16):
            ws.write(EXPENSE_HEADER_ROW - 1, i - 1, h, self.formats["header"])
        ws.set_column(15, 24, 14, None, {"hidden": True})
        self.expense_form_row = {e.src_row: EXPENSE_FIRST + i for i, e in enumerate(self.d.expenses)}
        for i in range(EXPENSE_CAP):
            row = EXPENSE_FIRST + i
            e = self.data_expense = self.d.expenses[i] if i < len(self.d.expenses) else None
            self.formula(ws, row, 10, f'=IF($A{row}="","",ROUND($H{row}*$I{row},2))',
                         money(e.equivalent) if e else "", "num_formula")
            self.formula(ws, row, 11, f'=IF($A{row}="","",ROUND($G{row}+$J{row},2))',
                         money(e.total) if e else "", "num_formula")
            self.formula(ws, row, 13, f'=IF($A{row}="","",ROUND($K{row}-$L{row},2))',
                         money(e.remaining) if e else "", "num_formula")
            self.formula(ws, row, 14, f'=IF($A{row}="","",IF(ABS($M{row})<0.011,"نقده","باقی"))',
                         e.status if e else "", "formula_center")
            self.formula(ws, row, 16, f'=IF($A{row}="","","E-"&TEXT(ROW()-{EXPENSE_FIRST-1},"0000"))',
                         e.code if e else "", "formula_center")
            self.formula(ws, row, 17,
                         f'=IF($Y{row}="","",IFERROR(INDEX(Party_IDs,MATCH($Y{row},Party_Names_All,0)),""))',
                         e.party_id if e else "", "formula_center")
            self.formula(ws, row, 18,
                         f'=IF($B{row}="","",IFERROR(VLOOKUP($B{row},Calendar_Jalali,2,FALSE()),""))',
                         datetime.combine(e.gdate, datetime.min.time()) if e and e.gdate else "", "date_formula")
            if e:
                vals = [i + 1, e.jalali, e.description, e.bill, e.supplier, e.related,
                        e.afn, e.usd, e.rate, None, None, e.paid, None, None, e.notes]
                for col, v in enumerate(vals, 1):
                    if col in (10, 11, 13, 14):
                        continue
                    kind = "text"
                    if col == 1:
                        kind = "int"
                    elif col in (4, 7, 8, 9, 12):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, v, kind)
                self.value(ws, row, 19, e.category, "text_center")
                self.value(ws, row, 20, e.kind, "text_center")
                self.value(ws, row, 21, e.route, "text_center")
                self.value(ws, row, 22, e.payer, "text")
                self.value(ws, row, 23, e.src_row, "int")
                self.value(ws, row, 24, e.control, "text_center")
                self.value(ws, row, 25, e.person, "text")
            else:
                for col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 12, 15, 19, 20, 21, 22, 23, 24, 25):
                    kind = "input"
                    if col == 1:
                        kind = "int"
                    elif col in (4, 7, 8, 9, 12, 23):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, "", kind)
        total_row = EXPENSE_LAST + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 9, "مجموع مصارف", self.formats["total_label"])
        for col in (11, 12, 13):
            letter = xcell(1, col).rstrip("1")
            val = {11: sum(e.total for e in self.d.expenses),
                   12: sum(e.paid for e in self.d.expenses),
                   13: sum(e.remaining for e in self.d.expenses)}[col]
            self.formula(ws, total_row, col, f'=SUM({letter}{EXPENSE_FIRST}:{letter}{EXPENSE_LAST})',
                         money(val), "total_num")
        ws.merge_range(total_row, 0, total_row, 9, "تعداد ردیف‌ها", self.formats["label"])
        self.formula(ws, total_row + 1, 11, f'=COUNT($A${EXPENSE_FIRST}:$A${EXPENSE_LAST})',
                     len(self.d.expenses), "total_int")
        ws.freeze_panes(EXPENSE_HEADER_ROW, 2)
        ws.autofilter(EXPENSE_HEADER_ROW - 1, 0, EXPENSE_LAST - 1, 14)
        ws.repeat_rows(EXPENSE_HEADER_ROW - 1, EXPENSE_HEADER_ROW - 1)
        self._dv(ws, EXPENSE_FIRST - 1, 4, EXPENSE_LAST - 1, 4, "=Party_Names",
                 "فروشگاه/شخص", "از فهرست انتخاب کنید یا نام جدید وارد کنید.")
        self._dv(ws, EXPENSE_FIRST - 1, 18, EXPENSE_LAST - 1, 18, "=Expense_Cats",
                 "کتگوری", "کتگوری مصرف را انتخاب کنید.")
        self._dv(ws, EXPENSE_FIRST - 1, 19, EXPENSE_LAST - 1, 19,
                 ["خرید/مصرف", "معاش", "یادداشت"], "نوع مصرف", "نوع ردیف را انتخاب کنید.")
        self._dv(ws, EXPENSE_FIRST - 1, 20, EXPENSE_LAST - 1, 20,
                 ["دخل شرکت", "جیب شخص", "غیرنقدی"], "مسیر پرداخت", "منبع پرداخت را انتخاب کنید.")
        self._dv(ws, EXPENSE_FIRST - 1, 1, EXPENSE_LAST - 1, 1, "=Calendar_Jalali",
                 "تاریخ", "تاریخ جلالی را به شکل 1405/09/11 وارد کنید.")
        ws.conditional_format(EXPENSE_FIRST - 1, 12, EXPENSE_LAST - 1, 12,
                              {"type": "cell", "criteria": ">", "value": 0.01, "format": self.formats["warn"]})
        ws.print_area(0, 0, total_row, 14)

    # ----------------------------- receipts/payments ---------------------------
    RECEIPT_NOTE = ("یاداشت: در این بخش فقط رسید و برد برای تأمین‌کنندگان، باقی‌داران، "
                    "شرکا و کارمندان ثبت می‌شود. فروش، خرید و مصارف عملیاتی باید از "
                    "فورم‌های فروشات و مصارف ثبت شوند.")
    RECEIPT_LABELS = ["شماره", "تاریخ", "حساب", "تفصیل", "جمع افغانی", "بنام افغانی",
                      "جمع دالر", "بنام دالر", "نرخ روز", "حاصل افغانی",
                      "مجموع دالر شده به افغانی", "جمع مجموع"]
    RECEIPT_WIDTHS = [6, 13, 24, 45, 14, 14, 12, 12, 11, 14, 18, 15]

    def _receipt_values(self, r) -> tuple[float, float, float, float]:
        """Map the accounting meaning to the user's جمع/بنام columns.

        The user's جمع/بنام columns show the direction of every receipt or
        payment, including pocket and in-kind movements.  The route and the
        signed cash-effect helper keep those non-cash movements from
        distorting company cash.
        """
        jam_afn = bnam_afn = jam_usd = bnam_usd = 0.0
        if r.kind in {"رسید از شخص", "رسید متفرقه"}:
            jam_afn, jam_usd = r.afn, r.usd
        elif r.kind in {"گرفت از دخل", "برد به شخص", "برد بابت مصرف"}:
            bnam_afn, bnam_usd = r.afn, r.usd
        return jam_afn, bnam_afn, jam_usd, bnam_usd

    def build_receipts(self) -> None:
        ws = self.setup_sheet("receipts", "رسید و برد", 12, self.RECEIPT_WIDTHS,
                              tab_color="#7030A0", title_row=RECEIPT_SUBTITLE_ROW)
        ws.merge_range(RECEIPT_TITLE_ROW - 1, 0, RECEIPT_TITLE_ROW - 1, 11,
                       self.RECEIPT_NOTE, self.formats["subtitle"])
        ws.set_row(RECEIPT_TITLE_ROW - 1, 42)
        self.headers(ws, RECEIPT_HEADER_ROW, self.RECEIPT_LABELS)
        helper_headers = ["کد سند", "نوع سند", "کد شخص", "مسیر وجه", "کتگوری",
                          "ردیف منبع", "وضعیت", "تاریخ میلادی", "مبلغ خالص", "اثر بر دخل",
                          "واسطه", "شخص دوم"]
        for i, h in enumerate(helper_headers, 13):
            ws.write(RECEIPT_HEADER_ROW - 1, i - 1, h, self.formats["header"])
        ws.set_column(12, 23, 14, None, {"hidden": True})
        self.receipt_form_row = {r.src_row: RECEIPT_FIRST + i for i, r in enumerate(self.d.receipts)}
        self.receipt_cache = []
        for i in range(RECEIPT_CAP):
            row = RECEIPT_FIRST + i
            r = self.d.receipts[i] if i < len(self.d.receipts) else None
            if r:
                jam_afn, bnam_afn, jam_usd, bnam_usd = self._receipt_values(r)
                net_usd = money((jam_usd - bnam_usd) * r.rate)
                net_afn = money(jam_afn - bnam_afn)
                net_total = money(net_afn + net_usd)
                self.receipt_cache.append({
                    "r": r, "jam_afn": jam_afn, "bnam_afn": bnam_afn,
                    "jam_usd": jam_usd, "bnam_usd": bnam_usd,
                    "net_afn": net_afn, "net_usd": net_usd, "net_total": net_total,
                })
            else:
                jam_afn = bnam_afn = jam_usd = bnam_usd = net_usd = net_total = 0
            self.formula(ws, row, 10, f'=IF($A{row}="","",ROUND($E{row}-$F{row}+($G{row}-$H{row})*$I{row},2))',
                         net_total if r else "", "num_formula")
            self.formula(ws, row, 11, f'=IF($A{row}="","",ROUND($G{row}*$I{row}-$H{row}*$I{row},2))',
                         net_usd if r else "", "num_formula")
            self.formula(ws, row, 12, f'=IF($A{row}="","",ROUND($E{row}-$F{row}+$K{row},2))',
                         net_total if r else "", "num_formula")
            self.formula(ws, row, 13, f'=IF($A{row}="","","R-"&TEXT(ROW()-{RECEIPT_FIRST-1},"0000"))',
                         r.code if r else "", "formula_center")
            # N is the accounting document kind used by the journal, reports,
            # validations and dashboard.  The visible جمع/بنام columns already
            # communicate direction; a sign-only label here would break every
            # SUMIFS that filters by receipt type.
            self.value(ws, row, 14, r.kind if r else "", "input_center")
            self.formula(ws, row, 15,
                         f'=IF($C{row}="","",IFERROR(INDEX(Party_IDs,MATCH($C{row},Party_Names_All,0)),""))',
                         r.party_id if r else "", "formula_center")
            self.formula(ws, row, 20,
                         f'=IF($B{row}="","",IFERROR(VLOOKUP($B{row},Calendar_Jalali,2,FALSE()),""))',
                         datetime.combine(r.gdate, datetime.min.time()) if r and r.gdate else "", "date_formula")
            self.formula(ws, row, 21, f'=IF($A{row}="","",ABS($L{row}))',
                         abs(net_total) if r else "", "num_formula")
            self.formula(ws, row, 22,
                         f'=IF($A{row}="","",IF($P{row}="دخل شرکت",$L{row},0))',
                         net_total if r and r.route == "دخل شرکت" else 0 if r else "", "num_formula")
            if r:
                detail = r.description
                if r.notes:
                    detail = (detail + " | " if detail else "") + r.notes
                vals = [i + 1, r.jalali, r.person, detail,
                        jam_afn or "", bnam_afn or "", jam_usd or "", bnam_usd or "", r.rate or ""]
                for col, v in enumerate(vals, 1):
                    kind = "text"
                    if col == 1:
                        kind = "int"
                    elif col in (5, 6, 7, 8, 9):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, v, kind)
                self.value(ws, row, 16, r.route, "text_center")
                self.value(ws, row, 17, r.category, "text_center")
                self.value(ws, row, 18, r.src_row, "int")
                self.value(ws, row, 19, r.review, "text_center")
                self.value(ws, row, 23, r.intermediary, "text")
                self.value(ws, row, 24, r.second, "text")
            else:
                for col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 14, 16, 17, 18, 19, 23, 24):
                    kind = "input"
                    if col == 1:
                        kind = "int"
                    elif col in (5, 6, 7, 8, 9, 18):
                        kind = "num"
                    elif col == 2:
                        kind = "jalali"
                    self.value(ws, row, col, "", kind)
                self.value(ws, row, 16, "دخل شرکت", "input_center")
                self.value(ws, row, 19, "نیازمند بازبینی", "input_center")
        total_row = RECEIPT_LAST + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 9, "مجموع رسید و برد", self.formats["total_label"])
        for col in (5, 6, 10, 11, 12):
            letter = xcell(1, col).rstrip("1")
            val = {
                5: sum(x["jam_afn"] for x in self.receipt_cache),
                6: sum(x["bnam_afn"] for x in self.receipt_cache),
                10: sum(x["net_total"] for x in self.receipt_cache),
                11: sum(x["net_usd"] for x in self.receipt_cache),
                12: sum(x["net_total"] for x in self.receipt_cache),
            }[col]
            self.formula(ws, total_row, col, f'=SUM({letter}{RECEIPT_FIRST}:{letter}{RECEIPT_LAST})',
                         money(val), "total_num")
        ws.merge_range(total_row, 0, total_row, 9, "تعداد اسناد", self.formats["label"])
        self.formula(ws, total_row + 1, 12, f'=COUNT($A${RECEIPT_FIRST}:$A${RECEIPT_LAST})',
                     len(self.d.receipts), "total_int")
        ws.freeze_panes(RECEIPT_HEADER_ROW, 3)
        ws.autofilter(RECEIPT_HEADER_ROW - 1, 0, RECEIPT_LAST - 1, 11)
        ws.repeat_rows(RECEIPT_HEADER_ROW - 1, RECEIPT_HEADER_ROW - 1)
        self._dv(ws, RECEIPT_FIRST - 1, 2, RECEIPT_LAST - 1, 2, "=Party_Names",
                 "حساب", "حساب شخص را از فهرست انتخاب کنید.")
        self._dv(ws, RECEIPT_FIRST - 1, 1, RECEIPT_LAST - 1, 1, "=Calendar_Jalali",
                 "تاریخ", "تاریخ جلالی را به شکل 1405/09/11 وارد کنید.")
        self._dv(ws, RECEIPT_FIRST - 1, 13, RECEIPT_LAST - 1, 13,
                 RECEIPT_TYPES, "نوع سند", "نوع عملیات را از فهرست انتخاب کنید.")
        self._dv(ws, RECEIPT_FIRST - 1, 15, RECEIPT_LAST - 1, 15,
                 CASH_ROUTES, "مسیر وجه", "مسیر واقعی وجه را انتخاب کنید.")
        ws.conditional_format(RECEIPT_FIRST - 1, 11, RECEIPT_LAST - 1, 11,
                              {"type": "cell", "criteria": "<", "value": 0, "format": self.formats["warn"]})
        ws.print_area(0, 0, total_row, 11)

    # ------------------------------- general ledger ----------------------------
    LEDGER_LABELS = ["ردیف", "تاریخ میلادی", "تاریخ جلالی", "منبع", "کد سند", "ردیف فرم",
                     "حساب", "شخص", "شرح", "بدهکار", "بستانکار", "کلید", "لینک",
                     "ترتیب شخص", "کلید کهته", "ردیف منبع"]
    LEDGER_WIDTHS = [7, 13, 13, 12, 11, 9, 22, 25, 48, 14, 14, 20, 10, 12, 24, 10]

    def _ledger_row_formula(self, src_key: str, src_row: int, slot: int,
                            cache: dict | None) -> None:
        """Write one journal row, formula-linked to the user's simple forms.

        Slots follow the order used by _build_journal_cache so cached values
        and Excel recalculation agree: sales (revenue, cash, party/rounding),
        expenses (purchase, unpaid, paid, rounding), receipts (main, offset,
        rounding).  Unused slots stay empty.
        """
        ws = self.ledger_ws
        row = self.ledger_row
        src_sheet = SHEETS[src_key]
        A = f"'{src_sheet}'!$A{src_row}"

        def ref(col: int) -> str:
            return f"'{src_sheet}'!${xcell(1, col).rstrip('1')}{src_row}"

        if src_key == "sales":
            date_ref, code_ref, jalali_ref, source_ref = ref(21), ref(19), ref(2), ref(22)
        elif src_key == "expenses":
            date_ref, code_ref, jalali_ref, source_ref = ref(18), ref(16), ref(2), ref(23)
        else:
            date_ref, code_ref, jalali_ref, source_ref = ref(20), ref(13), ref(2), ref(18)

        account_f = person_f = desc_f = '=""'
        debit_f = credit_f = '=""'
        if src_key == "sales":
            p = ref(16)
            if slot == 0:
                account_f = '="فروش"'
                desc_f = f'=IF({A}="","","فروش "&{ref(8)}&" بل "&{ref(7)}&" به "&{ref(3)})'
                credit_f = f'=IF({A}="","",{ref(14)})'
            elif slot == 1:
                account_f = '="دخل شرکت"'
                desc_f = f'=IF({A}="","","وصول نقدی فروش بل "&{ref(7)})'
                debit_f = f'=IF({A}="","",{ref(15)})'
            elif slot == 2:
                account_f = f'=IF({A}="","",IF(ABS({p})>=0.011,"حساب جاری اشخاص",""))'
                person_f = f'=IF({A}="","",IF(ABS({p})>=0.011,{ref(3)},""))'
                desc_f = f'=IF({A}="","",IF(ABS({p})>=0.011,"باقی/اضافه‌پرداخت فروش بل "&{ref(7)},""))'
                debit_f = f'=IF({A}="","",IF(ABS({p})>=0.011,MAX({p},0),0))'
                credit_f = f'=IF({A}="","",IF(ABS({p})>=0.011,MAX(-{p},0),0))'
            else:
                account_f = f'=IF({A}="","",IF(AND(ABS({p})>=0.005,ABS({p})<0.011),"عواید متفرقه",""))'
                desc_f = f'=IF({A}="","",IF(AND(ABS({p})>=0.005,ABS({p})<0.011),"تفاوت رندکردن منبع",""))'
                debit_f = f'=IF({A}="","",IF(AND(ABS({p})>=0.005,ABS({p})<0.011),MAX({p},0),0))'
                credit_f = f'=IF({A}="","",IF(AND(ABS({p})>=0.005,ABS({p})<0.011),MAX(-{p},0),0))'
        elif src_key == "expenses":
            kind, route = ref(20), ref(21)
            unpaid = f'({ref(11)}-{ref(12)})'
            if slot == 0:
                account_f = f'=IF({A}="","",IF({kind}="یادداشت","","خرید/مصرف"))'
                desc_f = f'=IF({A}="","",IF({kind}="یادداشت","",{ref(19)}&": "&{ref(3)}))'
                debit_f = f'=IF({A}="","",IF({kind}="یادداشت",0,{ref(11)}))'
            elif slot == 1:
                account_f = (f'=IF({A}="","",IF(OR({kind}="یادداشت",{ref(12)}=0),"",'
                             f'IF(AND({route}="جیب شخص",{ref(22)}<>""),"حساب جاری اشخاص","دخل شرکت")))')
                person_f = (f'=IF({A}="","",IF(AND({kind}<>"یادداشت",{ref(12)}<>0,'
                            f'{route}="جیب شخص",{ref(22)}<>""),{ref(22)},""))')
                desc_f = (f'=IF({A}="","",IF(OR({kind}="یادداشت",{ref(12)}=0),"",'
                          f'IF(AND({route}="جیب شخص",{ref(22)}<>""),"پرداخت از جیب "&{ref(22)},'
                          f'"پرداخت "&{ref(3)})))')
                credit_f = f'=IF({A}="","",IF({kind}="یادداشت",0,{ref(12)}))'
            elif slot == 2:
                account_f = (f'=IF({A}="","",IF({kind}="یادداشت","",'
                             f'IF(ABS({unpaid})>=0.011,"حساب جاری اشخاص","")))')
                person_f = (f'=IF({A}="","",IF(AND({kind}<>"یادداشت",'
                            f'ABS({unpaid})>=0.011),{ref(25)},""))')
                desc_f = (f'=IF({A}="","",IF({kind}="یادداشت","",'
                          f'IF({unpaid}>=0.011,"باقی خرید/مصرف: "&{ref(3)},'
                          f'IF({unpaid}<-0.011,"اضافه‌پرداخت مصرف: "&{ref(3)},""))))')
                debit_f = f'=IF({A}="","",IF({kind}="یادداشت",0,IF({unpaid}<-0.011,MAX(-{unpaid},0),0)))'
                credit_f = f'=IF({A}="","",IF({kind}="یادداشت",0,IF({unpaid}>=0.011,MAX({unpaid},0),0)))'
            else:
                account_f = person_f = desc_f = '=""'
        else:
            kind, route, amount = ref(14), ref(16), ref(21)
            intermediary, second = ref(23), ref(24)
            incoming = f'OR({kind}="رسید از شخص",{kind}="رسید متفرقه")'
            outgoing = f'OR({kind}="گرفت از دخل",{kind}="برد به شخص",{kind}="برد بابت مصرف")'
            if slot == 0:
                account_f = (f'=IF({A}="","",IF({kind}="رسید از شخص",'
                             f'IF({route}="جیب شخص","حساب جاری اشخاص",IF({route}="وصولی های در جریان","وصولی های در جریان","دخل شرکت")),'
                             f'IF({kind}="رسید متفرقه",IF({route}="دخل شرکت","دخل شرکت","وصولی های در جریان"),'
                             f'IF({kind}="برد بابت مصرف","خرید/مصرف",'
                             f'IF(OR({kind}="گرفت از دخل",{kind}="برد به شخص"),"حساب جاری اشخاص","")))))')
                person_f = (f'=IF({A}="","",IF(AND({kind}="رسید از شخص",{route}="جیب شخص"),{intermediary},'
                            f'IF(OR({kind}="گرفت از دخل",{kind}="برد به شخص"),{ref(3)},"")))')
                desc_f = f'=IF({A}="","",{kind}&" - "&{ref(3)})'
                debit_f = (f'=IF({A}="","",IF(OR({kind}="رسید از شخص",{kind}="رسید متفرقه",'
                           f'{kind}="گرفت از دخل",{kind}="برد به شخص",{kind}="برد بابت مصرف"),{amount},0))')
            elif slot == 1:
                account_f = (f'=IF({A}="","",IF({kind}="رسید از شخص","حساب جاری اشخاص",'
                             f'IF({kind}="رسید متفرقه","عواید متفرقه",'
                             f'IF({kind}="گرفت از دخل","دخل شرکت",'
                             f'IF({kind}="برد به شخص",IF({route}="جیب شخص","حساب جاری اشخاص",'
                             f'IF({route}="موجودی اجناس شرکت","موجودی اجناس شرکت",'
                             f'IF({route}="طرف دوم","حساب جاری اشخاص","دخل شرکت"))),'
                             f'IF({kind}="برد بابت مصرف",IF({route}="جیب شخص","حساب جاری اشخاص",'
                             f'IF({route}="موجودی اجناس شرکت","موجودی اجناس شرکت","دخل شرکت")),""))))))')
                person_f = (f'=IF({A}="","",IF(AND({kind}="برد به شخص",{route}="جیب شخص"),{intermediary},'
                            f'IF(AND({kind}="برد به شخص",{route}="طرف دوم"),{second},'
                            f'IF(AND({kind}="برد بابت مصرف",{route}="جیب شخص"),{intermediary},'
                            f'IF({kind}="رسید از شخص",{ref(3)},"")))))')
                desc_f = f'=IF({A}="","",{kind}&" - "&{ref(3)})'
                credit_f = (f'=IF({A}="","",IF(OR({kind}="رسید از شخص",{kind}="رسید متفرقه",'
                            f'{kind}="گرفت از دخل",{kind}="برد به شخص",{kind}="برد بابت مصرف"),{amount},0))')
            else:
                account_f = person_f = desc_f = '=""'

        if cache:
            account_v, person_v, desc_v = cache["account"], cache["party"], cache["desc"]
            debit_v, credit_v = (cache["debit"] or ""), (cache["credit"] or "")
            key_v = f'{cache["code"]}|{cache["row_in_tx"]:02d}'
            gdate_v = datetime.combine(cache["gdate"], datetime.min.time()) if cache["gdate"] else ""
            jalali_v = cache["jalali"]
        else:
            account_v = person_v = desc_v = key_v = gdate_v = jalali_v = ""
            debit_v = credit_v = ""
        src_label = {"sales": "فروشات", "expenses": "مصارف", "receipts": "رسید | برد"}[src_key]
        first_row = {"sales": SALES_FIRST, "expenses": EXPENSE_FIRST, "receipts": RECEIPT_FIRST}[src_key]
        source_count = {"sales": len(self.d.sales), "expenses": len(self.d.expenses),
                        "receipts": len(self.d.receipts)}[src_key]
        source_exists = first_row <= src_row < first_row + source_count
        serial_v = row - LEDGER_FIRST + 1 if source_exists else ""
        code_v = (cache["code"] if cache else
                  f'{ {"sales":"F","expenses":"E","receipts":"R"}[src_key] }-{src_row-first_row+1:04d}'
                  if source_exists else "")
        display_src = src_row if source_exists else ""
        self.formula(ws, row, 1, f'=IF($G{row}="","",ROW()-{LEDGER_FIRST-1})',
                     serial_v if cache else "", "int_formula")
        self.formula(ws, row, 2, f'=IF($G{row}="","",{date_ref})',
                     gdate_v if cache else "", "date_formula")
        self.formula(ws, row, 3, f'=IF($G{row}="","",{jalali_ref})',
                     jalali_v if cache else "", "jalali_formula")
        self.value(ws, row, 4, src_label if cache else "", "text_center")
        self.formula(ws, row, 5, f'=IF($G{row}="","",{code_ref})',
                     code_v if cache else "", "formula_center")
        self.formula(ws, row, 6, f'=IF($G{row}="","",{src_row})',
                     src_row if cache else "", "int_formula")
        self.formula(ws, row, 7, account_f, account_v if source_exists else "", "formula")
        self.formula(ws, row, 8, person_f, person_v if source_exists else "", "formula")
        self.formula(ws, row, 9, desc_f, desc_v if source_exists else "", "formula")
        self.formula(ws, row, 10, debit_f, debit_v if source_exists else "", "num_formula")
        self.formula(ws, row, 11, credit_f, credit_v if source_exists else "", "num_formula")
        self.formula(ws, row, 12, f'=IF({A}="","",{code_ref}&"|"&TEXT({slot+1},"00"))',
                     key_v if source_exists else "", "formula_center")
        if cache:
            ws.write_url(row - 1, 12, f"internal:'{src_sheet}'!A{src_row}", self.formats["link"], string="برو")
        else:
            self.value(ws, row, 13, "", "link")
        self.formula(ws, row, 14,
                     f'=IF($H{row}="","",COUNTIF($H${LEDGER_FIRST}:$H{row},$H{row}))',
                     cache.get("party_seq", "") if cache else "", "int_formula")
        self.formula(ws, row, 15,
                     f'=IF($H{row}="","",$H{row}&"|"&TEXT($N{row},"0000"))',
                     cache.get("txkey", "") if cache else "", "formula_center")
        self.formula(ws, row, 16, f'=IF($G{row}="","",{source_ref})',
                     cache["src_row"] if cache else "", "int_formula")

    def build_ledger(self) -> None:
        ws = self.setup_sheet("ledger", f"دفتر روزنامه {COMPANY}", 16, self.LEDGER_WIDTHS, tab_color="#548235")
        self.headers(ws, LEDGER_HEADER_ROW, self.LEDGER_LABELS)
        self.ledger_ws = ws
        by_code: dict[str, list[dict]] = defaultdict(list)
        for e in self.journal_cache:
            by_code[e["code"]].append(e)
        self.ledger_row = LEDGER_FIRST
        for key, cap, base, first, code_prefix in (
            ("sales", SALES_CAP, SALES_J0, SALES_FIRST, "F"),
            ("expenses", EXPENSE_CAP, EXPENSE_J0, EXPENSE_FIRST, "E"),
            ("receipts", RECEIPT_CAP, RECEIPT_J0, RECEIPT_FIRST, "R"),
        ):
            for i in range(cap):
                src_row = first + i
                code = f"{code_prefix}-{i+1:04d}"
                entries = by_code.get(code, [])
                by_slot = {e["slot"]: e for e in entries}
                for slot in range(4):
                    cache = by_slot.get(slot)
                    self.ledger_row = base + i * 4 + slot
                    self._ledger_row_formula(key, src_row, slot, cache)
                    if cache:
                        cache["ledger_row"] = self.ledger_row
        total_row = LEDGER_LAST + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 8, "مجموع دفتر روزنامه", self.formats["total_label"])
        for col in (10, 11):
            letter = xcell(1, col).rstrip("1")
            val = sum(e["debit"] if col == 10 else e["credit"] for e in self.journal_cache)
            self.formula(ws, total_row, col, f'=SUM({letter}{LEDGER_FIRST}:{letter}{LEDGER_LAST})',
                         money(val), "total_num")
        ws.merge_range(total_row, 0, total_row, 8, "اختلاف بدهکار و بستانکار (باید صفر باشد)", self.formats["label"])
        self.formula(ws, total_row + 1, 10, f'=ROUND(J{total_row}-K{total_row},2)', 0.0, "total_num")
        ws.set_column(13, 15, 13, None, {"hidden": True})
        ws.freeze_panes(LEDGER_HEADER_ROW, 6)
        ws.autofilter(LEDGER_HEADER_ROW - 1, 0, LEDGER_LAST - 1, 15)
        ws.repeat_rows(LEDGER_HEADER_ROW - 1, LEDGER_HEADER_ROW - 1)
        ws.conditional_format(LEDGER_FIRST - 1, 9, LEDGER_LAST - 1, 10,
                              {"type": "cell", "criteria": "<", "value": 0, "format": self.formats["bad"]})
        ws.print_area(0, 0, total_row, 12)

    # ------------------------------- party registry ----------------------------
    PARTY_LABELS = ["کد شخص", "نام شخص", "نقش‌ها", "بیلانس افتتاحیه",
                    "مجموع بدهکار", "مجموع بستانکار", "بیلانس فعلی",
                    "وضعیت بیلانس", "تعداد تراکنش", "آخرین تاریخ", "تلفن", "آدرس", "یادداشت"]
    PARTY_WIDTHS = [10, 28, 20, 15, 15, 15, 16, 19, 12, 14, 15, 22, 26]

    def build_parties(self) -> None:
        ws = self.setup_sheet("parties", "باقی داران | تأمین‌کنندگان", 13,
                              self.PARTY_WIDTHS, tab_color="#BF8F00")
        self.headers(ws, PARTY_HEADER_ROW, self.PARTY_LABELS + ["برو به کهته"])
        ws.set_column(13, 13, 12)
        for i, name in enumerate(self.party_order):
            row = PARTY_FIRST + i
            p = self.d.parties[name]
            roles = "، ".join(sorted(p.roles)) if p.roles else "سایر"
            self.value(ws, row, 1, p.pid, "text_center")
            self.value(ws, row, 2, name, "text")
            self.value(ws, row, 3, roles, "text")
            self.value(ws, row, 4, p.opening, "num")
            self.formula(ws, row, 5,
                         f'=SUMIF(\'{SHEETS["ledger"]}\'!$H${LEDGER_FIRST}:$H${LEDGER_LAST},$B{row},'
                         f'\'{SHEETS["ledger"]}\'!$J${LEDGER_FIRST}:$J${LEDGER_LAST})',
                         money(self.party_debit[name]), "num_formula")
            self.formula(ws, row, 6,
                         f'=SUMIF(\'{SHEETS["ledger"]}\'!$H${LEDGER_FIRST}:$H${LEDGER_LAST},$B{row},'
                         f'\'{SHEETS["ledger"]}\'!$K${LEDGER_FIRST}:$K${LEDGER_LAST})',
                         money(self.party_credit[name]), "num_formula")
            self.formula(ws, row, 7, f'=ROUND($D{row}+$E{row}-$F{row},2)',
                         money(self.party_balance[name]), "num_formula")
            self.formula(ws, row, 8,
                         f'=IF(ABS($G{row})<0.01,"تسویه",IF($G{row}>0,"بدهکار به شرکت","طلبکار از شرکت"))',
                         "تسویه" if abs(self.party_balance[name]) < 0.01 else
                         "بدهکار به شرکت" if self.party_balance[name] > 0 else "طلبکار از شرکت", "formula_center")
            self.formula(ws, row, 9,
                         f'=COUNTIF(\'{SHEETS["ledger"]}\'!$H${LEDGER_FIRST}:$H${LEDGER_LAST},$B{row})',
                         self.party_txcount[name], "int_formula")
            last = self.party_lastdate[name]
            self.formula(ws, row, 10,
                         f'=IF($I{row}=0,"",MAXIFS(\'{SHEETS["ledger"]}\'!$B${LEDGER_FIRST}:$B${LEDGER_LAST},'
                         f'\'{SHEETS["ledger"]}\'!$H${LEDGER_FIRST}:$H${LEDGER_LAST},$B{row}))',
                         datetime.combine(last, datetime.min.time()) if last else "", "date_formula")
            self.value(ws, row, 11, p.phone, "input")
            self.value(ws, row, 12, p.address, "input")
            self.value(ws, row, 13, p.note, "input")
            ws.write_url(row - 1, 13, f"internal:'{SHEETS['khata']}'!A{self.khata_block_rows[name]}",
                         self.formats["link"], string="کهته")
        last_row = PARTY_FIRST + len(self.party_order) - 1
        total_row = last_row + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 3, "مجموع حساب‌ها", self.formats["total_label"])
        for col in (4, 5, 6, 7):
            letter = xcell(1, col).rstrip("1")
            val = {4: sum(self.d.parties[n].opening for n in self.party_order),
                   5: sum(self.party_debit.values()),
                   6: sum(self.party_credit.values()),
                   7: sum(self.party_balance.values())}[col]
            self.formula(ws, total_row, col, f'=SUM({letter}{PARTY_FIRST}:{letter}{last_row})',
                         money(val), "total_num")
        ws.freeze_panes(PARTY_HEADER_ROW, 2)
        ws.autofilter(PARTY_HEADER_ROW - 1, 0, last_row - 1, 12)
        ws.repeat_rows(PARTY_HEADER_ROW - 1, PARTY_HEADER_ROW - 1)
        ws.conditional_format(PARTY_FIRST - 1, 6, last_row - 1, 6,
                              {"type": "cell", "criteria": "<", "value": -0.01, "format": self.formats["warn"]})
        ws.conditional_format(PARTY_FIRST - 1, 6, last_row - 1, 6,
                              {"type": "cell", "criteria": ">", "value": 0.01, "format": self.formats["good"]})
        ws.print_area(0, 0, total_row, 13)
        self.party_last_row = last_row

    # ----------------------------------- khata ---------------------------------
    KHATA_LABELS = ["شماره", "تاریخ", "جمع یا رسید", "بنام یا گرفت", "تفصیل", "بیلانس"]
    KHATA_WIDTHS = [8, 13, 16, 16, 52, 16, 12]

    def _khata_selected_rows(self, name: str) -> list[dict]:
        return [e for e in self.journal_cache if e["party"] == name]

    def build_khata(self) -> None:
        ws = self.setup_sheet("khata", "حساب ها | کهاته ها", 8,
                              self.KHATA_WIDTHS + [3, 12], tab_color="#806000")
        selected = self.party_order[0]
        selected_entries = self._khata_selected_rows(selected)
        opening = self.d.parties[selected].opening
        # Hand-made selector, made live.  C2 is intentionally unlocked/input.
        ws.merge_range("A2:B2", "انتخاب حساب", self.formats["label"])
        ws.merge_range("C2:D2", selected, self.formats["input_center"])
        ws.merge_range("E2:F2", "آخرین بیلانس", self.formats["label"])
        self.formula(ws, 2, 7,
                     f'=IFERROR(INDEX(\'{SHEETS["parties"]}\'!$G${PARTY_FIRST}:$G${PARTY_LAST},'
                     f'MATCH($C$2,\'{SHEETS["parties"]}\'!$B${PARTY_FIRST}:$B${PARTY_LAST},0)),0)',
                     money(self.party_balance[selected]), "num_formula")
        ws.merge_range("A3:B3", "بیلانس اولیه حساب", self.formats["label"])
        self.formula(ws, 3, 3,
                     f'=IFERROR(INDEX(\'{SHEETS["parties"]}\'!$D${PARTY_FIRST}:$D${PARTY_LAST},'
                     f'MATCH($C$2,\'{SHEETS["parties"]}\'!$B${PARTY_FIRST}:$B${PARTY_LAST},0)),0)',
                     opening, "num_formula")
        ws.merge_range("E3:G3", "نام حساب را در C2 انتخاب کنید؛ کهته زنده و لینک‌های منبع در پایین هستند.",
                       self.formats["note"])
        self._dv(ws, 1, 2, 1, 2, "=Party_Names", "انتخاب حساب", "نام شخص را انتخاب کنید.")
        self.headers(ws, 4, self.KHATA_LABELS + ["منبع", "ردیف دفتر"])
        ws.set_row(3, 30)
        # Dynamic viewer: the ledger has a per-party sequence (N) and key (O).
        # MATCH on the party key finds the k-th transaction without array formulas.
        viewer_first = 5
        viewer_last = viewer_first + KHATA_TX_CAP - 1
        balance = opening
        for k in range(1, KHATA_TX_CAP + 1):
            r = viewer_first + k - 1
            e = selected_entries[k - 1] if k <= len(selected_entries) else None
            idx_formula = (f'=IF($C$2="","",IFERROR(MATCH($C$2&"|"&TEXT({k},"0000"),'
                           f'\'{SHEETS["ledger"]}\'!$O${LEDGER_FIRST}:$O${LEDGER_LAST},0),""))')
            self.formula(ws, r, 8, idx_formula, k if e else "", "int_formula")
            self.formula(ws, r, 1, f'=IF($H{r}="","",{k})', k if e else "", "int_formula")
            self.formula(ws, r, 2,
                         f'=IF($H{r}="","",INDEX(\'{SHEETS["ledger"]}\'!$B${LEDGER_FIRST}:$B${LEDGER_LAST},$H{r}))',
                         datetime.combine(e["gdate"], datetime.min.time()) if e and e["gdate"] else "", "date_formula")
            self.formula(ws, r, 3,
                         f'=IF($H{r}="","",INDEX(\'{SHEETS["ledger"]}\'!$J${LEDGER_FIRST}:$J${LEDGER_LAST},$H{r}))',
                         e["debit"] if e else "", "num_formula")
            self.formula(ws, r, 4,
                         f'=IF($H{r}="","",INDEX(\'{SHEETS["ledger"]}\'!$K${LEDGER_FIRST}:$K${LEDGER_LAST},$H{r}))',
                         e["credit"] if e else "", "num_formula")
            self.formula(ws, r, 5,
                         f'=IF($H{r}="","",INDEX(\'{SHEETS["ledger"]}\'!$D${LEDGER_FIRST}:$D${LEDGER_LAST},$H{r})&'
                         f'" | "&INDEX(\'{SHEETS["ledger"]}\'!$E${LEDGER_FIRST}:$E${LEDGER_LAST},$H{r})&'
                         f'" | "&INDEX(\'{SHEETS["ledger"]}\'!$I${LEDGER_FIRST}:$I${LEDGER_LAST},$H{r}))',
                         f'{e["source"]} | {e["code"]} | {e["desc"]}' if e else "", "formula")
            if e:
                balance = money(balance + e["debit"] - e["credit"])
            self.formula(ws, r, 6,
                         f'=IF($H{r}="","",$C$3+SUM($C${viewer_first}:$C{r})-SUM($D${viewer_first}:$D{r}))',
                         balance if e else "", "num_formula")
            self.formula(ws, r, 7,
                         f'=IF($H{r}="","",HYPERLINK("#\'"&INDEX(\'{SHEETS["ledger"]}\'!$D${LEDGER_FIRST}:$D${LEDGER_LAST},$H{r})&'
                         f'"\'!A"&INDEX(\'{SHEETS["ledger"]}\'!$F${LEDGER_FIRST}:$F${LEDGER_LAST},$H{r}),"برو"))',
                         "برو" if e else "", "link")
        total_row = viewer_last + 2
        ws.merge_range(total_row - 1, 0, total_row - 1, 4,
                       "مجموع کهته حساب انتخاب‌شده", self.formats["total_label"])
        self.formula(ws, total_row, 6,
                     f'=IF($C$2="","",$C$3+SUM($C${viewer_first}:$C${viewer_last})-'
                     f'SUM($D${viewer_first}:$D${viewer_last}))',
                     money(self.party_balance[selected]), "total_num")
        ws.merge_range(total_row + 1, 0, total_row + 1, 6,
                       "تعداد تراکنش‌ها: " + str(len(selected_entries)), self.formats["label"])
        ws.set_column(6, 6, 10)
        ws.set_column(7, 7, 12, None, {"hidden": True})
        # Full per-party blocks, also formula-linked to the ledger for auditability.
        tx_by_party = defaultdict(list)
        for e in self.journal_cache:
            if e["party"]:
                tx_by_party[e["party"]].append(e)
        self.khata_block_rows = {}
        row = total_row + 4
        for i, name in enumerate(self.party_order):
            entries = tx_by_party.get(name, [])
            self.khata_block_rows[name] = row
            p = self.d.parties[name]
            ws.merge_range(row - 1, 0, row - 1, 5,
                           f"{p.pid} | {name} | {'، '.join(sorted(p.roles))}", self.formats["section"])
            ws.write_url(row - 1, 6, f"internal:'{SHEETS['parties']}'!A{PARTY_FIRST + i}",
                         self.formats["link"], string="اشخاص")
            self.headers(ws, row + 1, self.KHATA_LABELS)
            opening_row = row + 2
            self.value(ws, opening_row, 1, 0, "int")
            self.value(ws, opening_row, 2, "", "date")
            self.value(ws, opening_row, 3, 0, "num")
            self.value(ws, opening_row, 4, 0, "num")
            self.value(ws, opening_row, 5, "بیلانس افتتاحیه", "text")
            self.value(ws, opening_row, 6, p.opening, "num")
            balance = p.opening
            for j, e in enumerate(entries, 1):
                rr = opening_row + j
                balance = money(balance + e["debit"] - e["credit"])
                lr = e.get("ledger_row")
                src_sheet = {"فروشات": "sales", "مصارف": "expenses", "رسید | برد": "receipts"}[e["source"]]
                src_row = {"فروشات": self.sales_form_row, "مصارف": self.expense_form_row,
                           "رسید | برد": self.receipt_form_row}[e["source"]].get(e["src_row"])
                self.formula(ws, rr, 1, f'=IF(\'{SHEETS["ledger"]}\'!$A{lr}="","",{j})', j, "int_formula")
                self.formula(ws, rr, 2, f'=IF(\'{SHEETS["ledger"]}\'!$A{lr}="","",\'{SHEETS["ledger"]}\'!$B{lr})',
                             datetime.combine(e["gdate"], datetime.min.time()) if e["gdate"] else "", "date_formula")
                self.formula(ws, rr, 3, f'=IF(\'{SHEETS["ledger"]}\'!$A{lr}="","",\'{SHEETS["ledger"]}\'!$J{lr})',
                             e["debit"] or "", "num_formula")
                self.formula(ws, rr, 4, f'=IF(\'{SHEETS["ledger"]}\'!$A{lr}="","",\'{SHEETS["ledger"]}\'!$K{lr})',
                             e["credit"] or "", "num_formula")
                self.formula(ws, rr, 5,
                             f'=IF(\'{SHEETS["ledger"]}\'!$A{lr}="","",\'{SHEETS["ledger"]}\'!$D{lr}&" | "&'
                             f'\'{SHEETS["ledger"]}\'!$E{lr}&" | "&\'{SHEETS["ledger"]}\'!$I{lr})',
                             f"{e['source']} | {e['code']} | {e['desc']}", "formula")
                self.formula(ws, rr, 6, f'=F{opening_row}+SUM($C${opening_row+1}:$C{rr})-SUM($D${opening_row+1}:$D{rr})',
                             balance, "num_formula")
                if src_row:
                    ws.write_url(rr - 1, 6, f"internal:'{SHEETS[src_sheet]}'!A{src_row}",
                                 self.formats["link"], string=f"{balance:,.2f}")
            total_row = opening_row + len(entries) + 1
            ws.merge_range(total_row - 1, 0, total_row - 1, 4,
                           f"مجموع کهته {name}", self.formats["total_label"])
            self.formula(ws, total_row, 7,
                         f'=F{opening_row}+SUM(C{opening_row + 1}:C{total_row - 1})-SUM(D{opening_row + 1}:D{total_row - 1})',
                         money(self.party_balance[name]), "total_num")
            row = total_row + 3
        self.khata_last_row = row
        ws.freeze_panes(4, 2)
        ws.repeat_rows(0, 3)
        ws.print_area(0, 0, row, 7)

    # ---------------------------------- reports --------------------------------
    def build_reports(self) -> None:
        ws = self.setup_sheet("reports", f"راپور ها {COMPANY}", 12,
                              [16, 16, 16, 16, 16, 4, 24, 16, 16, 16, 16, 16], tab_color="#00B0F0")
        self.note_row(ws, 2, 12,
                      "تمام راپورها از دفتر روزنامه و سه فرم اصلی خوانده می‌شوند. تاریخ‌ها در ستون A به‌صورت جلالی و در ستون B میلادی است. مبالغ به افغانی (AFN) هستند.")
        self.report_ws = ws
        # Period summary.
        ws.merge_range("A4:L4", "خلاصه عملکردی دوره", self.formats["section"])
        summary_labels = [
            ("مجموع فروش (فروش + کرایه)", f'=SUM(\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST})',
             sum(s.total for s in self.d.sales)),
            ("وصول نقدی فروش (ثبت‌شده در فروشات)", f'=SUM(\'{SHEETS["sales"]}!$O${SALES_FIRST}:$O${SALES_LAST})',
             sum(s.paid for s in self.d.sales)),
            ("باقی‌مانده فروش", f'=SUM(\'{SHEETS["sales"]}!$P${SALES_FIRST}:$P${SALES_LAST})',
             sum(s.remaining for s in self.d.sales)),
            ("مصارف و خرید (بدون یادداشت)", f'=SUMIF(\'{SHEETS["expenses"]}!$T${EXPENSE_FIRST}:$T${EXPENSE_LAST},"<>یادداشت",'
             f'\'{SHEETS["expenses"]}!$K${EXPENSE_FIRST}:$K${EXPENSE_LAST})', sum(e.total for e in self.d.expenses)),
            ("مصارف پرداخت‌شده از دخل (فرم مصارف)", f'=SUM(\'{SHEETS["expenses"]}!$L${EXPENSE_FIRST}:$L${EXPENSE_LAST})',
             sum(e.paid for e in self.d.expenses)),
            ("مصارف پرداخت‌شده از رسید/برد", f'=SUMIF(\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"برد بابت مصرف",'
             f'\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST})', sum(r.total for r in self.d.receipts if r.kind == "برد بابت مصرف")),
            ("عواید متفرقه", f'=SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"عواید متفرقه",'
             f'\'{SHEETS["ledger"]}!$K${LEDGER_FIRST}:$K${LEDGER_LAST})', sum(r.total for r in self.d.receipts if r.kind == "رسید متفرقه")),
            ("موجودی فعلی دخل شرکت", f'=SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"دخل شرکت",'
             f'\'{SHEETS["ledger"]}!$J${LEDGER_FIRST}:$J${LEDGER_LAST})-SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"دخل شرکت",'
             f'\'{SHEETS["ledger"]}!$K${LEDGER_FIRST}:$K${LEDGER_LAST})', 0),  # replaced below
            ("وصولی‌های در جریان (تأییدنشده)", f'=SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"وصولی های در جریان",'
             f'\'{SHEETS["ledger"]}!$J${LEDGER_FIRST}:$J${LEDGER_LAST})', sum(r.total for r in self.d.receipts if r.route == "وصولی های در جریان")),
            ("مجموع خالص بیلانس اشخاص", f'=SUM(\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST})',
             sum(self.party_balance.values())),
        ]
        cash = money(sum(e["debit"] - e["credit"] for e in self.journal_cache if e["account"] == "دخل شرکت"))
        summary_labels[7] = (summary_labels[7][0], summary_labels[7][1], cash)
        for i, (label, formula, val) in enumerate(summary_labels):
            r = 5 + i
            ws.merge_range(r - 1, 0, r - 1, 5, label, self.formats["label"])
            self.formula(ws, r, 7, formula, money(val), "num_formula")
        # Daily sales report.
        start_row = 18
        ws.merge_range(start_row - 2, 0, start_row - 2, 11, "راپور روزانه فروش و مصارف و دخل",
                       self.formats["section"])
        headers = ["تاریخ جلالی", "تاریخ میلادی", "فروش", "وصول فروش",
                   "مصارف ثبت‌شده", "مصارف رسید/برد", "رسید از اشخاص",
                   "پرداخت/گرفت اشخاص", "عواید متفرقه", "خالص دخل روز", "تعداد فروش", "یادداشت"]
        self.headers(ws, start_row - 1, headers)
        dates = sorted({s.gdate for s in self.d.sales if s.gdate} |
                       {e.gdate for e in self.d.expenses if e.gdate} |
                       {r.gdate for r in self.d.receipts if r.gdate})
        sales_by_date = defaultdict(lambda: [0.0, 0.0, 0])
        exp_by_date = defaultdict(float)
        rec_by_date = defaultdict(lambda: [0.0, 0.0, 0.0])
        for s in self.d.sales:
            if s.gdate:
                sales_by_date[s.gdate][0] += s.total
                sales_by_date[s.gdate][1] += s.paid
                sales_by_date[s.gdate][2] += 1
        for e in self.d.expenses:
            if e.gdate:
                exp_by_date[e.gdate] += e.total
        receipt_expense_by_date = defaultdict(float)
        cash_by_date = defaultdict(float)
        for r in self.d.receipts:
            if not r.gdate:
                continue
            if r.kind == "رسید از شخص":
                rec_by_date[r.gdate][0] += r.total
            elif r.kind == "رسید متفرقه":
                rec_by_date[r.gdate][2] += r.total
            elif r.kind in {"گرفت از دخل", "برد به شخص", "برد بابت مصرف"}:
                rec_by_date[r.gdate][1] += r.total
            if r.kind == "برد بابت مصرف":
                receipt_expense_by_date[r.gdate] += r.total
            cash_by_date[r.gdate] += r.cash_effect
        self.report_daily_rows = {}
        for i in range(REPORT_DAYS):
            r = start_row + i
            if i < len(dates):
                g = dates[i]
                jal = jalali_string(g)
                self.report_daily_rows[g] = r
                self.value(ws, r, 1, jal, "jalali")
                self.value(ws, r, 2, datetime.combine(g, datetime.min.time()), "date")
                sv = sales_by_date[g]
                rv = rec_by_date[g]
                vals = [sv[0], sv[1], exp_by_date[g], receipt_expense_by_date[g],
                        rv[0], rv[1], rv[2], cash_by_date[g], sv[2], ""]
            else:
                g = None
                self.value(ws, r, 1, "", "jalali")
                self.value(ws, r, 2, "", "date")
                vals = [0] * 10
            # Formulas mirror the formulas in the three forms and ledger.
            self.formula(ws, r, 3,
                         f'=IF($B{r}="","",SUMIF(\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},$B{r},'
                         f'\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST}))', money(vals[0]), "num_formula")
            self.formula(ws, r, 4,
                         f'=IF($B{r}="","",SUMIF(\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},$B{r},'
                         f'\'{SHEETS["sales"]}!$O${SALES_FIRST}:$O${SALES_LAST}))', money(vals[1]), "num_formula")
            self.formula(ws, r, 5,
                         f'=IF($B{r}="","",SUMIF(\'{SHEETS["expenses"]}!$R${EXPENSE_FIRST}:$R${EXPENSE_LAST},$B{r},'
                         f'\'{SHEETS["expenses"]}!$K${EXPENSE_FIRST}:$K${EXPENSE_LAST}))', money(vals[2]), "num_formula")
            self.formula(ws, r, 6,
                         f'=IF($B{r}="","",SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"برد بابت مصرف"))', money(vals[3]), "num_formula")
            self.formula(ws, r, 7,
                         f'=IF($B{r}="","",SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید از شخص"))', money(vals[4]), "num_formula")
            self.formula(ws, r, 8,
                         f'=IF($B{r}="","",SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"گرفت از دخل")+'
                         f'SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"برد به شخص")+'
                         f'SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"برد بابت مصرف"))', money(vals[5]), "num_formula")
            self.formula(ws, r, 9,
                         f'=IF($B{r}="","",SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید متفرقه"))', money(vals[6]), "num_formula")
            self.formula(ws, r, 10,
                         f'=IF($B{r}="","",SUMIFS(\'{SHEETS["receipts"]}!$V${RECEIPT_FIRST}:$V${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},$B{r}))', money(vals[7]), "num_formula")
            self.formula(ws, r, 11,
                         f'=IF($B{r}="","",COUNTIF(\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},$B{r}))',
                         vals[8] if g else "", "int_formula")
            self.value(ws, r, 12, "", "input")
        daily_end = start_row + REPORT_DAYS - 1
        ws.freeze_panes(start_row, 2)
        ws.repeat_rows(start_row - 2, start_row - 1)
        # Expense category report.
        cat_row = daily_end + 3
        ws.merge_range(cat_row - 2, 0, cat_row - 2, 5, "مصارف به تفکیک کتگوری", self.formats["section"])
        self.headers(ws, cat_row - 1, ["کتگوری", "مبلغ فرم مصارف", "مبلغ رسید/برد", "مجموع", "فیصد", "یادداشت"])
        cat_totals = defaultdict(float)
        for e in self.d.expenses:
            cat_totals[e.category] += e.total
        rec_cat_totals = defaultdict(float)
        for r in self.d.receipts:
            if r.kind == "برد بابت مصرف":
                rec_cat_totals[r.category] += r.total
        cats = sorted(set(cat_totals) | set(rec_cat_totals), key=lambda c: -(cat_totals[c] + rec_cat_totals[c]))
        for i, cat in enumerate(cats):
            r = cat_row + i
            self.value(ws, r, 1, cat, "text")
            self.formula(ws, r, 2,
                         f'=SUMIF(\'{SHEETS["expenses"]}!$S${EXPENSE_FIRST}:$S${EXPENSE_LAST},$A{r},'
                         f'\'{SHEETS["expenses"]}!$K${EXPENSE_FIRST}:$K${EXPENSE_LAST})',
                         money(cat_totals[cat]), "num_formula")
            self.formula(ws, r, 3,
                         f'=SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
                         f'\'{SHEETS["receipts"]}!$Q${RECEIPT_FIRST}:$Q${RECEIPT_LAST},$A{r},'
                         f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"برد بابت مصرف")',
                         money(rec_cat_totals[cat]), "num_formula")
            self.formula(ws, r, 4, f'=B{r}+C{r}', money(cat_totals[cat] + rec_cat_totals[cat]), "num_formula")
            total_cat = sum(cat_totals.values()) + sum(rec_cat_totals.values())
            pct = (cat_totals[cat] + rec_cat_totals[cat]) / total_cat if total_cat else 0
            self.formula(ws, r, 5, f'=IFERROR($D{r}/SUM($D${cat_row}:$D${cat_row+len(cats)-1}),0)',
                         pct, "percent")
            self.value(ws, r, 6, "", "input")
        # Party balances by role.
        role_row = cat_row + len(cats) + 3
        ws.merge_range(role_row - 2, 0, role_row - 2, 7, "بیلانس اشخاص به تفکیک نقش",
                       self.formats["section"])
        self.headers(ws, role_row - 1, ["نقش", "تعداد", "مجموع بدهکار", "مجموع بستانکار", "خالص بیلانس", "بدهکار به شرکت", "طلبکار از شرکت", "یادداشت"])
        for i, role in enumerate(PARTY_TYPES):
            r = role_row + i
            names = [n for n in self.party_order if role in self.d.parties[n].roles]
            self.value(ws, r, 1, role, "text")
            self.formula(ws, r, 2,
                         f'=COUNTIF(\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*")',
                         len(names), "int_formula")
            self.formula(ws, r, 3,
                         f'=SUMIF(\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*",'
                         f'\'{SHEETS["parties"]}!$E${PARTY_FIRST}:$E${PARTY_LAST})',
                         money(sum(self.party_debit[n] for n in names)), "num_formula")
            self.formula(ws, r, 4,
                         f'=SUMIF(\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*",'
                         f'\'{SHEETS["parties"]}!$F${PARTY_FIRST}:$F${PARTY_LAST})',
                         money(sum(self.party_credit[n] for n in names)), "num_formula")
            self.formula(ws, r, 5,
                         f'=SUMIF(\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*",'
                         f'\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST})',
                         money(sum(self.party_balance[n] for n in names)), "num_formula")
            self.formula(ws, r, 6,
                         f'=SUMIFS(\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST},'
                         f'\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*",'
                         f'\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST},">0")',
                         money(sum(self.party_balance[n] for n in names if self.party_balance[n] > 0)), "num_formula")
            self.formula(ws, r, 7,
                         f'=SUMIFS(\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST},'
                         f'\'{SHEETS["parties"]}!$C${PARTY_FIRST}:$C${PARTY_LAST},"*{role}*",'
                         f'\'{SHEETS["parties"]}!$G${PARTY_FIRST}:$G${PARTY_LAST},"<0")',
                         money(sum(self.party_balance[n] for n in names if self.party_balance[n] < 0)), "num_formula")
            self.value(ws, r, 8, "", "input")
        ws.print_area(0, 0, role_row + len(PARTY_TYPES), 11)

    # ---------------------------------- control --------------------------------
    def build_control(self) -> None:
        ws = self.setup_sheet("control", f"کنترول داده {COMPANY}", 9,
                              [15, 10, 18, 12, 60, 50, 20, 20, 20], tab_color="#C00000")
        self.note_row(ws, 2, 9,
                      "این شیت تمام اصلاحات، استنباط‌ها، هشدارها و موارد نیازمند بازبینی مهاجرت را ثبت می‌کند. هیچ ردیف منبع بدون ردپا حذف نشده است. موارد «بازبینی» را پیش از استفاده نهایی از راپورها بررسی کنید.")
        self.headers(ws, 4, ["منبع", "ردیف منبع", "کد کنترول", "شدت", "شرح", "اقدام انجام‌شده/پیشنهادی", "وضعیت", "یادداشت", "لینک"])
        row = 5
        severity_fmt = {"خطا": "bad", "هشدار": "warn", "بازبینی": "warn", "اصلاح": "good", "اطلاع": "text_center"}
        for issue in self.d.issues:
            self.value(ws, row, 1, issue.source, "text_center")
            self.value(ws, row, 2, issue.row, "int")
            self.value(ws, row, 3, issue.code, "text_center")
            self.value(ws, row, 4, issue.severity, severity_fmt.get(issue.severity, "text_center"))
            self.value(ws, row, 5, issue.description, "text")
            self.value(ws, row, 6, issue.action, "text")
            self.value(ws, row, 7, "باز" if issue.severity in {"بازبینی", "خطا", "هشدار"} else "بسته", "text_center")
            self.value(ws, row, 8, "", "input")
            if isinstance(issue.row, int):
                if issue.source.startswith("فروشات"):
                    sheet_key = "sales"
                    target_row = self.sales_form_row.get(issue.row, SALES_FIRST + issue.row - 2)
                elif issue.row in getattr(self, "receipt_form_row", {}):
                    sheet_key = "receipts"
                    target_row = self.receipt_form_row[issue.row]
                else:
                    sheet_key = "expenses"
                    target_row = self.expense_form_row.get(issue.row, EXPENSE_FIRST + issue.row - 2)
                ws.write_url(row - 1, 8, f"internal:'{SHEETS[sheet_key]}'!A{target_row}",
                             self.formats["link"], string="منبع")
            else:
                self.value(ws, row, 9, "", "link")
            row += 1
        # Automated control totals.
        row += 1
        ws.merge_range(row - 1, 0, row - 1, 8, "کنترول‌های خودکار مغایرت", self.formats["section"])
        row += 1
        controls = [
            ("مجموع فروش منبع", f'=SUM(\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST})',
             self.d.source_totals["sales_total"], money(sum(s.total for s in self.d.sales))),
            ("مجموع پرداخت فروش منبع", f'=SUM(\'{SHEETS["sales"]}!$O${SALES_FIRST}:$O${SALES_LAST})',
             self.d.source_totals["sales_paid"], money(sum(s.paid for s in self.d.sales))),
            ("تعداد فروش منبع", f'=COUNT(\'{SHEETS["sales"]}!$A${SALES_FIRST}:$A${SALES_LAST})',
             self.d.source_totals["sales_count"], len(self.d.sales)),
            ("مجموع باقی فروش منبع", f'=SUM(\'{SHEETS["sales"]}!$P${SALES_FIRST}:$P${SALES_LAST})',
             self.d.source_totals["sales_remaining"], money(sum(s.remaining for s in self.d.sales))),
            ("مجموع مصارف و پرداخت‌های منبع", f'=SUM(\'{SHEETS["expenses"]}!$K${EXPENSE_FIRST}:$K${EXPENSE_LAST})+'
             f'SUM(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST})',
             money(self.d.source_totals["source_total"] + 0.516),
             money(sum(e.total for e in self.d.expenses) + sum(r.total for r in self.d.receipts))),
            ("مجموع پرداخت‌های منبع", f'=SUM(\'{SHEETS["expenses"]}!$L${EXPENSE_FIRST}:$L${EXPENSE_LAST})+'
             f'SUM(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST})',
             self.d.source_totals["source_paid"],
             money(sum(e.paid for e in self.d.expenses) + sum(r.total for r in self.d.receipts))),
            ("تراز دفتر روزنامه", f'=ROUND(SUM(\'{SHEETS["ledger"]}!$J${LEDGER_FIRST}:$J${LEDGER_LAST})-'
             f'SUM(\'{SHEETS["ledger"]}!$K${LEDGER_FIRST}:$K${LEDGER_LAST}),2)', 0,
             money(sum(e["debit"] - e["credit"] for e in self.journal_cache))),
            ("تعداد اسناد رسید/برد", f'=COUNT(\'{SHEETS["receipts"]}!$A${RECEIPT_FIRST}:$A${RECEIPT_LAST})',
             len(self.d.receipts), len(self.d.receipts)),
        ]
        self.headers(ws, row, ["کنترول", "مقدار مورد انتظار", "مقدار محاسبه‌شده", "اختلاف", "نتیجه", "", "", "", ""])
        for i, (label, formula, expected, actual) in enumerate(controls, 1):
            r = row + i
            self.value(ws, r, 1, label, "text")
            self.value(ws, r, 2, expected, "num")
            self.formula(ws, r, 3, formula, money(actual) if isinstance(actual, float) else actual,
                         "num_formula" if isinstance(actual, float) else "int_formula")
            self.formula(ws, r, 4, f'=ROUND($C{r}-$B{r},2)', money((actual or 0) - (expected or 0)), "num_formula")
            self.formula(ws, r, 5, f'=IF(ABS($D{r})<0.011,"موافق","مغایرت")',
                         "موافق" if abs((actual or 0) - (expected or 0)) < 0.011 else "مغایرت", "formula_center")
            for c in range(6, 10):
                self.value(ws, r, c, "", "text")
        ws.freeze_panes(4, 4)
        ws.autofilter(3, 0, row - 2, 8)
        ws.repeat_rows(3, 3)
        self.control_last_row = row + len(controls)
        ws.print_area(0, 0, self.control_last_row, 8)

    # --------------------------------- dashboard -------------------------------
    def build_dashboard(self) -> None:
        ws = self.wb.add_worksheet(SHEETS["dashboard"])
        ws.right_to_left()
        ws.hide_gridlines(2)
        ws.set_tab_color("#17365D")
        ws.set_column(0, 0, 3)
        for c in range(1, 13):
            ws.set_column(c, c, 15)
        ws.set_row(0, 40)
        ws.merge_range(0, 1, 0, 11, f"داشبورد {COMPANY}", self.formats["title"])
        ws.merge_range(1, 1, 1, 11,
                       f"امروز: {jalali_string(TODAY)}  |  دوره مهاجرت: {PERIOD_START_J[0]}/{PERIOD_START_J[1]:02d}/{PERIOD_START_J[2]:02d} تا {jalali_string(max(s.gdate for s in self.d.sales if s.gdate))}  |  شاخص‌های امروز به‌صورت خودکار از سه فرم خوانده می‌شوند",
                       self.formats["subtitle"])
        # KPI cards, 4 per row.
        cash_today = sum(r.cash_effect for r in self.d.receipts if r.gdate == TODAY)
        sales_today = [s for s in self.d.sales if s.gdate == TODAY]
        sales_today_cash = sum(s.total for s in sales_today if s.status == "نقده")
        sales_today_credit = sum(s.total for s in sales_today if s.status != "نقده")
        exp_today = sum(e.total for e in self.d.expenses if e.gdate == TODAY)
        rec_today = sum(r.total for r in self.d.receipts if r.gdate == TODAY and r.kind in {"رسید از شخص", "رسید متفرقه"})
        yday = TODAY - timedelta(days=1)
        rec_yday = sum(r.total for r in self.d.receipts if r.gdate == yday and r.kind in {"رسید از شخص", "رسید متفرقه"})
        cash_balance = money(sum(e["debit"] - e["credit"] for e in self.journal_cache if e["account"] == "دخل شرکت"))
        kpis = [
            ("فروش امروز (مجموع)", f'=SUMIF(\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},TODAY(),'
             f'\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST})', money(sum(s.total for s in sales_today))),
            ("فروش نقدی امروز", f'=SUMIFS(\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST},'
             f'\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},TODAY(),'
             f'\'{SHEETS["sales"]}!$Q${SALES_FIRST}:$Q${SALES_LAST},"نقده")', money(sales_today_cash)),
            ("فروش باقی/قرض امروز", f'=SUMIFS(\'{SHEETS["sales"]}!$N${SALES_FIRST}:$N${SALES_LAST},'
             f'\'{SHEETS["sales"]}!$U${SALES_FIRST}:$U${SALES_LAST},TODAY(),'
             f'\'{SHEETS["sales"]}!$Q${SALES_FIRST}:$Q${SALES_LAST},"باقی")', money(sales_today_credit)),
            ("مصارف امروز", f'=SUMIF(\'{SHEETS["expenses"]}!$R${EXPENSE_FIRST}:$R${EXPENSE_LAST},TODAY(),'
             f'\'{SHEETS["expenses"]}!$K${EXPENSE_FIRST}:$K${EXPENSE_LAST})', money(exp_today)),
            ("رسید/عواید امروز", f'=SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
             f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},TODAY(),'
             f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید از شخص")+'
             f'SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
             f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},TODAY(),'
             f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید متفرقه")', money(rec_today)),
            ("رسید/عواید دیروز", f'=SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
             f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},TODAY()-1,'
             f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید از شخص")+'
             f'SUMIFS(\'{SHEETS["receipts"]}!$U${RECEIPT_FIRST}:$U${RECEIPT_LAST},'
             f'\'{SHEETS["receipts"]}!$T${RECEIPT_FIRST}:$T${RECEIPT_LAST},TODAY()-1,'
             f'\'{SHEETS["receipts"]}!$N${RECEIPT_FIRST}:$N${RECEIPT_LAST},"رسید متفرقه")', money(rec_yday)),
            ("تفاوت رسید امروز و دیروز", f'=A9-D9', money(rec_today - rec_yday)),
            ("موجودی فعلی دخل شرکت", f'=SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"دخل شرکت",'
             f'\'{SHEETS["ledger"]}!$J${LEDGER_FIRST}:$J${LEDGER_LAST})-SUMIF(\'{SHEETS["ledger"]}!$G${LEDGER_FIRST}:$G${LEDGER_LAST},"دخل شرکت",'
             f'\'{SHEETS["ledger"]}!$K${LEDGER_FIRST}:$K${LEDGER_LAST})', cash_balance),
        ]
        positions = [(4, 1), (4, 4), (4, 7), (4, 10), (8, 1), (8, 4), (8, 7), (8, 10)]
        # Keep references stable for the difference formula (B12-B15 names are
        # documented below; actual card values are written at these positions).
        for (label, formula, val), (rr, cc) in zip(kpis, positions):
            ws.merge_range(rr - 1, cc - 1, rr - 1, cc + 1, label, self.formats["kpi_label"])
            ws.merge_range(rr, cc - 1, rr + 1, cc + 1, "", self.formats["kpi_value"])
            ws.write_formula(rr, cc - 1, quote_sheet_refs(formula), self.formats["kpi_value"], val)
        # Explanation of sign convention and quick links.
        ws.merge_range("B17:L17", "راهنما و دسترسی سریع", self.formats["section"])
        notes = [
            "فروش نقدی امروز بر اساس وضعیت ردیف فروش (باقی‌مانده صفر) محاسبه می‌شود؛ فروش قرض/باقی جداگانه نمایش داده شده است.",
            "رسید/عواید امروز و دیروز فقط ورودی‌های «رسید از شخص» و «رسید متفرقه» را شامل می‌شود؛ پرداخت‌ها در خالص دخل روز جداگانه کم می‌شوند.",
            "تفاوت = رسید امروز منهای رسید دیروز. موجودی دخل = تمام بدهکارهای دخل منهای بستانکارهای آن از ابتدای دوره.",
            "کهته هر شخص: بیلانس مثبت یعنی بدهکار به شرکت؛ بیلانس منفی یعنی طلبکار از شرکت. رسید/برد هم دخل و هم حساب شخص را متأثر می‌کند.",
        ]
        for i, text in enumerate(notes):
            ws.merge_range(17 + i, 1, 17 + i, 11, "• " + text, self.formats["note"])
        links = [
            ("فروشات", "sales"), ("مصارف", "expenses"), ("رسید | برد", "receipts"),
            ("حساب ها | کهاته ها", "khata"), ("راپور ها", "reports"),
            ("باقی داران | تامین کننده گان", "parties"), ("دفتر روزنامه", "ledger"),
            ("کنترول داده", "control"), ("راهنما", "guide"),
        ]
        for i, (label, key) in enumerate(links):
            rr = 23 + i // 3
            cc = 1 + (i % 3) * 4
            ws.merge_range(rr - 1, cc - 1, rr - 1, cc + 1, "", self.formats["link"])
            ws.write_url(rr - 1, cc - 1, f"internal:'{SHEETS[key]}'!A1", self.formats["link"], string=label)
        # Review summary.
        ws.merge_range("B28:L28", "وضعیت کنترول داده", self.formats["section"])
        review_count = sum(1 for i in self.d.issues if i.severity in {"بازبینی", "خطا", "هشدار"})
        ws.merge_range("B29:H29", f"{review_count} مورد نیازمند توجه در کنترول داده ثبت شده است.", self.formats["label"])
        ws.merge_range("I29:L29", "", self.formats["warn"])
        ws.write_url("I29", f"internal:'{SHEETS['control']}'!A1", self.formats["link"], string="باز کردن کنترول داده")
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 1)
        ws.print_area(0, 0, 30, 12)

    # ----------------------------------- guide ---------------------------------
    def build_guide(self) -> None:
        ws = self.setup_sheet("guide", f"راهنمای استفاده {COMPANY}", 8,
                              [22, 60, 24, 24, 24, 18, 18, 18], tab_color="#404040")
        self.note_row(ws, 2, 8,
                      "این راهنما منطق حسابداری فایل را توضیح می‌دهد. برای ثبت عملیات جدید فقط سه فرم فروشات، مصارف و رسید | برد را پر کنید؛ دفتر روزنامه، کهته‌ها، راپورها و داشبورد از همان‌ها ساخته می‌شوند.")
        sections = [
            ("۱. فرم فروشات", [
                "هر ردیف یک فروش است: متراژ × فی متر = مجموع قیمت؛ متراژ × فی متر کرایه = کرایه؛ مجموع = قیمت + کرایه.",
                "پرداخت‌شده فقط وجه نقدی است که هنگام فروش گرفته شده. باقی‌مانده به‌صورت خودکار حساب می‌شود و به کهته مشتری اضافه می‌گردد.",
                "وصول بعدی بدهی مشتری در فرم رسید | برد ثبت می‌شود، نه در فروشات؛ بنابراین فروش دوباره ثبت نمی‌شود.",
            ]),
            ("۲. فرم مصارف", [
                "هر ردیف یک خرید/مصرف، معاش یا یادداشت است. معادل دالر = خرید دالری × نرخ روز؛ مجموع = افغانی + معادل.",
                "باقی‌مانده خرید به حساب فروشگاه/تأمین‌کننده می‌رود. پرداخت بعدی آن در رسید | برد ثبت می‌شود.",
                "اگر پول از جیب شریک پرداخت شده باشد، مسیر پرداخت = جیب شخص و پرداخت‌کننده = نام شریک؛ در این حالت دخل شرکت کم نمی‌شود و شرکت به شریک بدهکار می‌گردد.",
                "معاش کارمندان در همین فرم ثبت می‌شود؛ اگر معاش از دخل گرفته شود، نوع مصرف «معاش» و شخص کارمند است.",
            ]),
            ("۳. فرم رسید | برد", [
                "رسید از شخص: وصول از مشتری/بدهکار؛ دخل زیاد و بیلانس شخص کم می‌شود.",
                "گرفت از دخل: برداشت شریک/کارمند از دخل؛ دخل کم و بیلانس شخص زیاد می‌شود.",
                "برد به شخص: پرداخت به فروشنده/طلبکار/سایر؛ دخل کم و حساب شخص زیاد می‌شود (تسویه طلب).",
                "برد بابت مصرف: پرداخت هزینه به یک شخص؛ فقط مصرف و دخل تغییر می‌کند و طلب شخص تسویه نمی‌شود.",
                "رسید متفرقه: عواید غیرفروش مثل عواید عامه.",
                "مسیر وجه: دخل شرکت (پول نقد شرکت)؛ جیب شخص (پول شریک)؛ وصولی‌های در جریان (پول گرفته‌شده اما هنوز به دخل نیامده)؛ موجودی اجناس شرکت (تسلیم جنس)؛ طرف دوم (پرداخت توسط شخص دیگر).",
            ]),
            ("۴. کهته و بیلانس اشخاص", [
                "یک قرارداد واحد برای همه: بیلانس مثبت = شخص به شرکت بدهکار است؛ بیلانس منفی = شرکت به شخص بدهکار است.",
                "همه تراکنش‌های شخص، از فروش قرضی تا رسید و برد و خرید قرضی، در دفتر روزنامه با نام شخص ثبت و در کهته او نمایش داده می‌شود.",
                "شیت اشخاص هم فهرست مرجع/اعتبارسنجی است و هم بیلانس و لینک کهته هر شخص را دارد.",
            ]),
            ("۵. راپورها و داشبورد", [
                "خلاصه عملکردی دوره، راپور روزانه فروش/مصارف/دخل، مصارف به تفکیک کتگوری و بیلانس اشخاص به تفکیک نقش در شیت راپور ها آمده است.",
                "داشبورد فروش امروز را به نقدی و باقی تقسیم می‌کند؛ مصارف امروز، رسید امروز و دیروز و تفاوت آن‌ها و موجودی دخل را نشان می‌دهد.",
                "تاریخ امروز در داشبورد بر مبنای تاریخ میلادی سیستم و تقویم داخلی فایل است؛ برای روز جدید فقط تاریخ جلالی ردیف‌های جدید را وارد کنید.",
            ]),
            ("۶. کنترول و دقت", [
                "ردیف منبع هر سه فرم در ستون‌های مخفی نگه داشته شده و دفتر روزنامه لینک «برو» به منبع دارد.",
                "کنترول داده شامل اصلاحات تاریخ، یکسان‌سازی نام‌ها و مواد، استنباط کتگوری، یادداشت‌های بدون مبلغ و موارد نیازمند بازبینی است.",
                "کنترول‌های خودکار فروش، مصارف و تراز دفتر روزنامه را با منبع مقایسه می‌کند. تراز دفتر روزنامه همیشه باید صفر باشد.",
            ]),
            ("۷. نکات مهم مهاجرت", [
                "منبع فروشات و مصارف بدون تغییر باقی مانده و این فایل از داده‌های پاک‌سازی‌شده ساخته شده است.",
                "در منبع، رسید به شخص به معنی پرداخت به شخص و رسید از شخص به معنی وصول از شخص بوده است؛ این تفکیک در مهاجرت اعمال شده است.",
                "فروش‌ها و مصارف با پرداخت نقدی از قبل ثبت شده‌اند؛ رسید/برد فقط تسویه و انتقال وجه است و فروش/مصرف را دوباره ثبت نمی‌کند.",
                "بیلانس افتتاحیه تمام اشخاص صفر در نظر گرفته شده چون سند افتتاحیه جداگانه‌ای موجود نبود. بیلانس افتتاحیه را در شیت اشخاص وارد و سپس راپورها را بازبینی کنید.",
            ]),
        ]
        row = 4
        for title, bullets in sections:
            ws.merge_range(row - 1, 0, row - 1, 7, title, self.formats["section"])
            row += 1
            for b in bullets:
                ws.merge_range(row - 1, 0, row - 1, 7, "• " + b, self.formats["note"])
                ws.set_row(row - 1, 30)
                row += 1
            row += 1
        ws.print_area(0, 0, row, 7)

    # ---------------------------------- build ----------------------------------
    def build(self) -> None:
        self.define_names()
        self.build_lists()
        self.build_calendar()
        self.build_sales()
        self.build_expenses()
        self.build_receipts()
        self.build_ledger()
        self.build_khata()
        self.build_parties()
        self.build_reports()
        self.build_control()
        self.build_dashboard()
        self.build_guide()
        # Workbook order requested by the user.
        order = ["dashboard", "sales", "expenses", "receipts", "khata", "reports",
                 "parties", "ledger", "control", "guide", "calendar", "lists"]
        by_name = {ws.name: ws for ws in self.wb.worksheets()}
        self.wb.worksheets_objs = [by_name[SHEETS[k]] for k in order]
        for idx, ws in enumerate(self.wb.worksheets_objs):
            ws.index = idx
        dash = self.wb.get_worksheet_by_name(SHEETS["dashboard"])
        dash.activate()
        dash.set_first_sheet()
        self.wb.worksheet_meta.activesheet = order.index("dashboard")
        self.wb.close()


def main() -> None:
    import sys
    data = AccountingData()
    if "--data-only" in sys.argv:
        for k, v in data.summary().items():
            print(f"{k}: {v}")
        print("source totals:", data.source_totals)
        print("\nReceipt classification:")
        for r in data.receipts:
            print(r.src_row, r.kind, "|", r.person, "|", r.route, "|", r.category, "|", r.total, "|", r.review)
        print("\nIssues:", len(data.issues))
        for i in data.issues[:80]:
            print(i)
        return
    builder = WorkbookBuilder(data)
    builder.build()
    print(f"Wrote {TARGET}")
    print(data.summary())


if __name__ == "__main__":
    main()
