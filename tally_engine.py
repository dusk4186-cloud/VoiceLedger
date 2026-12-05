"""
Deterministic Python guardrails, masters fuzzy-matching, TallyPrime XML builder,
Excel audit log, and HTTP / Cloud Preview connectivity for VoiceLedger.
"""

from __future__ import annotations

import calendar
import datetime as dt
import hashlib
import json
import re
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from html import escape
from pathlib import Path
from typing import Literal, Optional

from openpyxl import Workbook, load_workbook
from pydantic import BaseModel, Field

try:
    from rapidfuzz import fuzz, process as rf_process
except ImportError:
    fuzz = None  # type: ignore[assignment]
    rf_process = None  # type: ignore[assignment]

from difflib import SequenceMatcher


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_MASTERS_PATH = BASE_DIR / "masters.json"
DEFAULT_AUDIT_LOG_PATH = BASE_DIR / "audit_log.xlsx"
DEFAULT_VOUCHER_XML_PATH = BASE_DIR / "voucher.xml"
DEFAULT_TALLY_URL = "http://localhost:9000"

AUDIT_HEADERS = [
    "Timestamp",
    "RemoteID",
    "VoucherType",
    "InvoiceNo",
    "NormalizedDate",
    "OriginalDate",
    "PartyLedger",
    "StockItem",
    "Quantity",
    "Unit",
    "Rate",
    "Amount",
    "Status",
    "TallyMode",
    "DurationSec",
    "FieldsCorrected",
]


class VoucherDraft(BaseModel):
    voucher_type: Literal["Purchase", "Sales"] = Field(default="Purchase")
    date: Optional[str] = Field(default=None, description="Invoice date (YYYY-MM-DD, DD-MM-YYYY, or YYYYMMDD)")
    invoice_no: Optional[str] = Field(default=None, description="Supplier invoice / voucher reference number")
    party_name: Optional[str] = Field(default=None, description="Supplier or customer ledger name")
    item_name: Optional[str] = Field(default=None, description="Stock item name")
    qty: Optional[float] = Field(default=None, description="Quantity")
    unit: str = Field(default="Nos", description="Unit of measure (e.g., Nos, Boxes, Kg, Mtr)")
    rate: Optional[float] = Field(default=None, description="Unit rate")
    amount: Optional[float] = Field(default=None, description="Total line/voucher amount")
    narration: Optional[str] = Field(default=None, description="Optional voucher narration")
    confidence_flags: list[str] = Field(default_factory=list, description="Fields marked unclear/missing during extraction")


@dataclass
class ValidationResult:
    valid: bool
    normalized_voucher: VoucherDraft
    normalized_date: str
    missing_fields: list[str] = field(default_factory=list)
    math_mismatch: Optional[str] = None
    duplicate_error: Optional[str] = None
    fuzzy_notes: list[str] = field(default_factory=list)
    alerts: list[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "valid": self.valid,
            "normalized_voucher": self.normalized_voucher.model_dump(),
            "normalized_date": self.normalized_date,
            "missing_fields": self.missing_fields,
            "math_mismatch": self.math_mismatch,
            "duplicate_error": self.duplicate_error,
            "fuzzy_notes": self.fuzzy_notes,
            "alerts": self.alerts,
        }


@dataclass
class TallyStatus:
    mode: Literal["live", "edu_local", "cloud_preview"]
    reachable: bool
    status_code: Optional[int]
    message: str


def _d2(val: float | Decimal) -> Decimal:
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def load_masters(path: Path = DEFAULT_MASTERS_PATH) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def parse_to_date(date_str: Optional[str]) -> dt.date:
    """Parse numeric and natural-language date formats; falls back to 2026-12-01."""
    if not date_str or not date_str.strip():
        return dt.date(2026, 12, 1)
    s = date_str.strip()
    formats = (
        "%Y%m%d",
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%d/%m/%Y",
        "%d-%b-%Y",
        "%d-%b-%y",
        "%d.%m.%Y",
        "%d %B %Y",
        "%d %b %Y",
        "%B %d %Y",
        "%b %d %Y",
    )
    cleaned = re.sub(r"(\d+)(st|nd|rd|th)\b", r"\1", s, flags=re.IGNORECASE)
    cleaned = re.sub(r"\bof\b", " ", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"[,]+", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    for candidate in (s, cleaned):
        for fmt in formats:
            try:
                return dt.datetime.strptime(candidate, fmt).date()
            except ValueError:
                continue
    return dt.date(2026, 12, 1)


def normalize_date_for_edu(date_str: Optional[str], edu_mode: bool = True) -> str:
    """
    Normalize a voucher date to YYYYMMDD.
    When edu_mode=True, maps any non-allowed day to 1st, 2nd, or 31st of that month
    so TallyPrime Educational Mode never rejects an entry on date restrictions.
    """
    parsed = parse_to_date(date_str)
    if not edu_mode:
        return parsed.strftime("%Y%m%d")

    last_day = calendar.monthrange(parsed.year, parsed.month)[1]
    if parsed.day in (1, 2) or (parsed.day == 31 and last_day == 31):
        norm_day = parsed.day
    elif parsed.day <= 15:
        norm_day = 1
    elif parsed.day >= 26 and last_day == 31:
        norm_day = 31
    else:
        norm_day = 2
    return dt.date(parsed.year, parsed.month, norm_day).strftime("%Y%m%d")


def _fuzzy_match(query: str, candidates: list[str], alias_map: dict[str, str], threshold: int = 70) -> tuple[str, Optional[str]]:
    cleaned = query.strip()
    if not cleaned:
        return cleaned, None

    lowered = cleaned.lower()
    if lowered in alias_map:
        canonical = alias_map[lowered]
        note = None if canonical == cleaned else f"Matched '{cleaned}' -> '{canonical}' (alias)"
        return canonical, note

    for c in candidates:
        if c.lower() == lowered:
            return c, None

    if rf_process is not None and fuzz is not None and candidates:
        best = rf_process.extractOne(cleaned, candidates, scorer=fuzz.WRatio)
        if best and best[1] >= threshold:
            return best[0], f"Fuzzy-matched '{cleaned}' -> '{best[0]}' ({best[1]:.0f}%)"
    elif candidates:
        scored = sorted(
            ((SequenceMatcher(None, lowered, c.lower()).ratio() * 100, c) for c in candidates),
            reverse=True,
        )
        if scored and scored[0][0] >= threshold:
            return scored[0][1], f"Fuzzy-matched '{cleaned}' -> '{scored[0][1]}' ({scored[0][0]:.0f}%)"

    return cleaned, f"Unmatched master '{cleaned}' (not in masters.json)"


def fuzzy_resolve_voucher(draft: VoucherDraft, masters: dict) -> tuple[VoucherDraft, list[str]]:
    notes: list[str] = []
    updated = draft.model_copy(deep=True)

    party_names = [p["name"] for p in masters.get("party_ledgers", [])]
    party_aliases: dict[str, str] = {}
    for p in masters.get("party_ledgers", []):
        for a in p.get("aliases", []):
            party_aliases[a.lower()] = p["name"]

    if updated.party_name:
        matched_party, note = _fuzzy_match(updated.party_name, party_names, party_aliases)
        updated.party_name = matched_party
        if note:
            notes.append(note)

    item_names = [i["name"] for i in masters.get("stock_items", [])]
    item_aliases: dict[str, str] = {}
    item_units: dict[str, str] = {}
    for i in masters.get("stock_items", []):
        item_units[i["name"]] = i.get("unit", "Nos")
        for a in i.get("aliases", []):
            item_aliases[a.lower()] = i["name"]

    if updated.item_name:
        matched_item, note = _fuzzy_match(updated.item_name, item_names, item_aliases)
        updated.item_name = matched_item
        if note:
            notes.append(note)
        if matched_item in item_units and (not updated.unit or updated.unit == "Nos"):
            updated.unit = item_units[matched_item]

    unit_names = [u["name"] for u in masters.get("units", [])]
    unit_aliases: dict[str, str] = {}
    for u in masters.get("units", []):
        for a in u.get("aliases", []):
            unit_aliases[a.lower()] = u["name"]

    if updated.unit:
        matched_unit, note = _fuzzy_match(updated.unit, unit_names, unit_aliases, threshold=65)
        updated.unit = matched_unit
        if note and "Unmatched" not in note:
            notes.append(note)

    return updated, notes


def check_duplicate_invoice(invoice_no: Optional[str], audit_path: Path = DEFAULT_AUDIT_LOG_PATH) -> Optional[str]:
    if not invoice_no or not audit_path.exists():
        return None
    target = invoice_no.strip().lower()
    if not target:
        return None
    wb = load_workbook(audit_path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(min_row=2, values_only=True)
    for row in rows:
        if row and len(row) >= 13 and row[3] is not None:
            status_val = str(row[12] or "")
            if status_val.startswith("TallyPrime Error:"):
                continue
            if str(row[3]).strip().lower() == target:
                wb.close()
                return f"Duplicate invoice detected: '{invoice_no}' already exists in {audit_path.name}."
    wb.close()
    return None


def validate_voucher(
    draft: VoucherDraft,
    masters_path: Path = DEFAULT_MASTERS_PATH,
    audit_path: Path = DEFAULT_AUDIT_LOG_PATH,
    edu_mode: bool = True,
) -> ValidationResult:
    masters = load_masters(masters_path)
    resolved, fuzzy_notes = fuzzy_resolve_voucher(draft, masters)
    norm_date = normalize_date_for_edu(resolved.date, edu_mode=edu_mode)

    missing: list[str] = []
    if not resolved.party_name:
        missing.append("party_name")
    if not resolved.item_name:
        missing.append("item_name")
    if resolved.qty is None or resolved.qty <= 0:
        missing.append("qty")
    if resolved.rate is None or resolved.rate <= 0:
        missing.append("rate")
    if not resolved.invoice_no:
        missing.append("invoice_no")

    # Deterministic Python math: compute amount if missing, else verify qty * rate == amount
    math_mismatch: Optional[str] = None
    if resolved.qty is not None and resolved.qty > 0 and resolved.rate is not None and resolved.rate > 0:
        try:
            expected_amt = _d2(Decimal(str(resolved.qty)) * Decimal(str(resolved.rate)))
            if resolved.amount is None or resolved.amount <= 0:
                resolved.amount = float(expected_amt)
            else:
                got_amt = _d2(resolved.amount)
                if abs(expected_amt - got_amt) > Decimal("0.01"):
                    math_mismatch = (
                        f"Math mismatch: {resolved.qty} x {resolved.rate:.2f} = {expected_amt:.2f}, "
                        f"but extracted amount is {got_amt:.2f}."
                    )
        except InvalidOperation:
            math_mismatch = "Invalid numeric values for qty, rate, or amount."
    elif resolved.amount is None or resolved.amount <= 0:
        missing.append("amount")

    # Include any extractor confidence flags that haven't been cleared yet
    for flag in resolved.confidence_flags:
        f_clean = flag.strip()
        if f_clean and f_clean not in missing:
            # Only keep flag if value is still missing or explicitly flagged unclear
            if getattr(resolved, f_clean, None) in (None, "", 0, 0.0):
                missing.append(f_clean)

    dup_err = check_duplicate_invoice(resolved.invoice_no, audit_path)

    alerts: list[str] = []
    if missing:
        alerts.append(f"Missing or unclear field(s): {', '.join(missing)}")
    if math_mismatch:
        alerts.append(math_mismatch)
    if dup_err:
        alerts.append(dup_err)

    is_valid = not missing and math_mismatch is None and dup_err is None
    return ValidationResult(
        valid=is_valid,
        normalized_voucher=resolved,
        normalized_date=norm_date,
        missing_fields=missing,
        math_mismatch=math_mismatch,
        duplicate_error=dup_err,
        fuzzy_notes=fuzzy_notes,
        alerts=alerts,
    )


def make_remote_id(voucher: VoucherDraft, norm_date: str) -> str:
    seed = f"{voucher.voucher_type}|{norm_date}|{voucher.invoice_no or ''}|{voucher.party_name or ''}|{voucher.item_name or ''}"
    digest = hashlib.sha256(seed.encode("utf-8")).hexdigest()[:32]
    return f"{digest[:8]}-{digest[8:12]}-{digest[12:16]}-{digest[16:20]}-{digest[20:32]}"


def build_voucher_xml(
    voucher: VoucherDraft,
    company: str = "TEST2",
    masters: Optional[dict] = None,
    edu_mode: bool = True,
) -> tuple[str, str, str]:
    """Return (xml_payload, remote_id, norm_date)."""
    masters_data = masters or load_masters()
    norm_date = normalize_date_for_edu(voucher.date, edu_mode=edu_mode)
    remote_id = make_remote_id(voucher, norm_date)

    is_purchase = voucher.voucher_type == "Purchase"
    trade_ledger = masters_data.get("trade_ledgers", {}).get(
        voucher.voucher_type,
        "Purchase Account" if is_purchase else "Sales Account",
    )
    qty = voucher.qty or 0
    rate = voucher.rate or 0
    amount = _d2(voucher.amount if voucher.amount is not None else Decimal(str(qty)) * Decimal(str(rate)))

    inv_pos = "Yes" if is_purchase else "No"
    inv_amt = f"-{amount:.2f}" if is_purchase else f"{amount:.2f}"
    party_pos = "No" if is_purchase else "Yes"
    party_amt = f"{amount:.2f}" if is_purchase else f"-{amount:.2f}"

    qty_display = f"{int(qty)}" if float(qty).is_integer() else f"{qty:g}"
    qty_str = f" {qty_display} {voucher.unit}"
    rate_str = f"{rate:.2f}/{voucher.unit}"
    ref = voucher.invoice_no or f"VL-{norm_date}"
    narration = voucher.narration or f"VoiceLedger {voucher.voucher_type} {ref}"

    xml = f"""<ENVELOPE>
 <HEADER>
  <TALLYREQUEST>Import Data</TALLYREQUEST>
 </HEADER>
 <BODY>
  <IMPORTDATA>
   <REQUESTDESC>
    <REPORTNAME>Vouchers</REPORTNAME>
    <STATICVARIABLES>
     <SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>
    </STATICVARIABLES>
   </REQUESTDESC>
   <REQUESTDATA>
    <TALLYMESSAGE xmlns:UDF="TallyUDF">
     <VOUCHER REMOTEID="{escape(remote_id)}" VCHTYPE="{escape(voucher.voucher_type)}" ACTION="Create" OBJVIEW="Invoice Voucher View">
      <DATE>{escape(norm_date)}</DATE>
      <REFERENCEDATE>{escape(norm_date)}</REFERENCEDATE>
      <NARRATION>{escape(narration)}</NARRATION>
      <VOUCHERTYPENAME>{escape(voucher.voucher_type)}</VOUCHERTYPENAME>
      <PARTYLEDGERNAME>{escape(voucher.party_name or '')}</PARTYLEDGERNAME>
      <PARTYNAME>{escape(voucher.party_name or '')}</PARTYNAME>
      <REFERENCE>{escape(ref)}</REFERENCE>
      <PERSISTEDVIEW>Invoice Voucher View</PERSISTEDVIEW>
      <VCHENTRYMODE>Item Invoice</VCHENTRYMODE>
      <EFFECTIVEDATE>{escape(norm_date)}</EFFECTIVEDATE>
      <ISINVOICE>Yes</ISINVOICE>
      <ALLINVENTORYENTRIES.LIST>
       <STOCKITEMNAME>{escape(voucher.item_name or '')}</STOCKITEMNAME>
       <ISDEEMEDPOSITIVE>{inv_pos}</ISDEEMEDPOSITIVE>
       <ISAUTONEGATE>No</ISAUTONEGATE>
       <RATE>{escape(rate_str)}</RATE>
       <AMOUNT>{inv_amt}</AMOUNT>
       <ACTUALQTY>{escape(qty_str)}</ACTUALQTY>
       <BILLEDQTY>{escape(qty_str)}</BILLEDQTY>
       <BATCHALLOCATIONS.LIST>
        <GODOWNNAME>Main Location</GODOWNNAME>
        <BATCHNAME>Primary Batch</BATCHNAME>
        <AMOUNT>{inv_amt}</AMOUNT>
        <ACTUALQTY>{escape(qty_str)}</ACTUALQTY>
        <BILLEDQTY>{escape(qty_str)}</BILLEDQTY>
       </BATCHALLOCATIONS.LIST>
       <ACCOUNTINGALLOCATIONS.LIST>
        <LEDGERNAME>{escape(trade_ledger)}</LEDGERNAME>
        <ISDEEMEDPOSITIVE>{inv_pos}</ISDEEMEDPOSITIVE>
        <ISPARTYLEDGER>No</ISPARTYLEDGER>
        <AMOUNT>{inv_amt}</AMOUNT>
       </ACCOUNTINGALLOCATIONS.LIST>
      </ALLINVENTORYENTRIES.LIST>
      <LEDGERENTRIES.LIST>
       <LEDGERNAME>{escape(voucher.party_name or '')}</LEDGERNAME>
       <ISDEEMEDPOSITIVE>{party_pos}</ISDEEMEDPOSITIVE>
       <ISPARTYLEDGER>Yes</ISPARTYLEDGER>
       <AMOUNT>{party_amt}</AMOUNT>
      </LEDGERENTRIES.LIST>
     </VOUCHER>
    </TALLYMESSAGE>
   </REQUESTDATA>
  </IMPORTDATA>
 </BODY>
</ENVELOPE>
"""
    return xml, remote_id, norm_date


def build_masters_xml(company: str = "TEST2", masters_path: Path = DEFAULT_MASTERS_PATH) -> str:
    masters = load_masters(masters_path)
    msgs: list[str] = []

    for u in masters.get("units", []):
        formal = (u.get("formal_name") or "").strip()
        orig_tag = f"\n      <ORIGINALNAME>{escape(formal)}</ORIGINALNAME>" if formal and formal.lower() != u["name"].lower() else ""
        msgs.append(
            f"""    <TALLYMESSAGE xmlns:UDF="TallyUDF">
     <UNIT NAME="{escape(u['name'])}" ACTION="Create">
      <NAME>{escape(u['name'])}</NAME>{orig_tag}
      <ISSIMPLEUNIT>Yes</ISSIMPLEUNIT>
     </UNIT>
    </TALLYMESSAGE>"""
        )

    for vtype, ledger_name in masters.get("trade_ledgers", {}).items():
        parent = "Purchase Accounts" if vtype == "Purchase" else "Sales Accounts"
        msgs.append(
            f"""    <TALLYMESSAGE xmlns:UDF="TallyUDF">
     <LEDGER NAME="{escape(ledger_name)}" ACTION="Create">
      <NAME>{escape(ledger_name)}</NAME>
      <PARENT>{escape(parent)}</PARENT>
      <AFFECTSSTOCK>Yes</AFFECTSSTOCK>
     </LEDGER>
    </TALLYMESSAGE>"""
        )

    for p in masters.get("party_ledgers", []):
        if p["name"] == "Cash":
            continue
        msgs.append(
            f"""    <TALLYMESSAGE xmlns:UDF="TallyUDF">
     <LEDGER NAME="{escape(p['name'])}" ACTION="Create">
      <NAME>{escape(p['name'])}</NAME>
      <PARENT>{escape(p.get('parent', 'Sundry Creditors'))}</PARENT>
      <ISBILLWISEON>No</ISBILLWISEON>
     </LEDGER>
    </TALLYMESSAGE>"""
        )

    for item in masters.get("stock_items", []):
        msgs.append(
            f"""    <TALLYMESSAGE xmlns:UDF="TallyUDF">
     <STOCKITEM NAME="{escape(item['name'])}" ACTION="Create">
      <NAME>{escape(item['name'])}</NAME>
      <BASEUNITS>{escape(item.get('unit', 'Nos'))}</BASEUNITS>
     </STOCKITEM>
    </TALLYMESSAGE>"""
        )

    body = "\n".join(msgs)
    return f"""<ENVELOPE>
 <HEADER>
  <TALLYREQUEST>Import Data</TALLYREQUEST>
 </HEADER>
 <BODY>
  <IMPORTDATA>
   <REQUESTDESC>
    <REPORTNAME>All Masters</REPORTNAME>
    <STATICVARIABLES>
     <SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>
    </STATICVARIABLES>
   </REQUESTDESC>
   <REQUESTDATA>
{body}
   </REQUESTDATA>
  </IMPORTDATA>
 </BODY>
</ENVELOPE>
"""


def check_tally_connectivity(url: str = DEFAULT_TALLY_URL, timeout: float = 1.5) -> TallyStatus:
    try:
        req = urllib.request.Request(url, method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode("utf-8", errors="replace")
            return TallyStatus(
                mode="live",
                reachable=True,
                status_code=resp.status,
                message=body.strip() or "TallyPrime Server is Running",
            )
    except urllib.error.HTTPError as exc:
        if exc.code == 403:
            return TallyStatus(
                mode="edu_local",
                reachable=True,
                status_code=403,
                message="TallyPrime is listening on port 9000 (Educational Mode blocks HTTP push with 403; local XML + Excel saved).",
            )
        return TallyStatus(
            mode="cloud_preview",
            reachable=False,
            status_code=exc.code,
            message=f"TallyPrime HTTP error {exc.code}; Cloud Preview Mode active.",
        )
    except Exception:
        return TallyStatus(
            mode="cloud_preview",
            reachable=False,
            status_code=None,
            message="TallyPrime localhost:9000 unreachable — Cloud Preview Mode active.",
        )


def parse_tally_response(resp_xml: str) -> dict[str, str]:
    cleaned = re.sub(r"&#(?:[0-8]|1[12]|1[4-9]|2\d|3[01]);", "", resp_xml)
    root = ET.fromstring(cleaned)
    out: dict[str, str] = {}
    for tag in ("CREATED", "ALTERED", "DELETED", "ERRORS", "LINEERROR", "EXCEPTIONS"):
        el = root.find(f".//{tag}")
        if el is not None and (el.text or "").strip():
            out[tag] = el.text.strip()
    return out


def append_audit_log(
    voucher: VoucherDraft,
    *,
    remote_id: str,
    norm_date: str,
    status: str,
    tally_mode: str,
    duration_sec: float = 0.0,
    fields_corrected: int = 0,
    audit_path: Path = DEFAULT_AUDIT_LOG_PATH,
) -> Path:
    if audit_path.exists():
        wb = load_workbook(audit_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "AuditLog"
        ws.append(AUDIT_HEADERS)

    ws.append([
        dt.datetime.now().isoformat(timespec="seconds"),
        remote_id,
        voucher.voucher_type,
        voucher.invoice_no or "",
        norm_date,
        voucher.date or "",
        voucher.party_name or "",
        voucher.item_name or "",
        voucher.qty or 0,
        voucher.unit,
        voucher.rate or 0,
        voucher.amount or 0,
        status,
        tally_mode,
        round(duration_sec, 2),
        fields_corrected,
    ])
    wb.save(audit_path)
    return audit_path


def push_to_tally(
    voucher: VoucherDraft,
    *,
    company: str = "TEST2",
    tally_url: str = DEFAULT_TALLY_URL,
    edu_mode: bool = True,
    duration_sec: float = 0.0,
    fields_corrected: int = 0,
    xml_out_path: Path = DEFAULT_VOUCHER_XML_PATH,
    audit_path: Path = DEFAULT_AUDIT_LOG_PATH,
    masters_path: Path = DEFAULT_MASTERS_PATH,
) -> dict:
    masters = load_masters(masters_path)
    xml_payload, remote_id, norm_date = build_voucher_xml(
        voucher, company=company, masters=masters, edu_mode=edu_mode
    )
    xml_out_path.write_text(xml_payload, encoding="utf-8")

    conn = check_tally_connectivity(tally_url)
    tally_response: dict[str, str] = {}
    push_status = "Cloud Preview (XML & Excel ready)"

    if conn.mode == "live":
        try:
            req = urllib.request.Request(
                tally_url,
                data=xml_payload.encode("utf-8"),
                headers={"Content-Type": "application/xml; charset=utf-8"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                raw = resp.read()
            resp_text = raw.decode("utf-16") if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else raw.decode("utf-8", errors="replace")
            tally_response = parse_tally_response(resp_text)
            if tally_response.get("ERRORS", "0") == "0" and tally_response.get("EXCEPTIONS", "0") == "0" and "LINEERROR" not in tally_response:
                push_status = f"Pushed to TallyPrime (CREATED={tally_response.get('CREATED', '0')})"
            else:
                err_detail = tally_response.get("LINEERROR") or f"EXCEPTIONS={tally_response.get('EXCEPTIONS', '0')}"
                push_status = f"TallyPrime Error: {err_detail}"
        except Exception as exc:
            push_status = f"Cloud Preview Fallback ({exc})"
    elif conn.mode == "edu_local":
        push_status = "Saved locally (TallyPrime Educational Mode 403 on port 9000; import voucher.xml via Alt+O)"

    append_audit_log(
        voucher,
        remote_id=remote_id,
        norm_date=norm_date,
        status=push_status,
        tally_mode=conn.mode,
        duration_sec=duration_sec,
        fields_corrected=fields_corrected,
        audit_path=audit_path,
    )

    return {
        "status": push_status,
        "tally_mode": conn.mode,
        "tally_message": conn.message,
        "remote_id": remote_id,
        "normalized_date": norm_date,
        "xml_path": str(xml_out_path),
        "audit_path": str(audit_path),
        "xml": xml_payload,
        "tally_response": tally_response,
    }
