"""
Sync TallyPrime All Masters XML -> masters.json.
Extracts Party Ledgers (Sundry Creditors/Debtors/Cash/Bank),
Purchase/Sales Ledgers, Units, and Stock Items (including aliases)
so VoiceLedger always matches the user's exact Tally naming.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_MASTERS_PATH = BASE_DIR / "masters.json"

PARTY_PARENTS = {"sundry creditors", "sundry debtors", "cash-in-hand", "bank accounts"}


def _decode_tally_xml(raw: bytes) -> str:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16")
    else:
        text = raw.decode("utf-8", errors="replace")
    return re.sub(r"&#(?:[0-8]|1[12]|1[4-9]|2\d|3[01]);", "", text)


def parse_tally_masters_xml(raw_bytes: bytes) -> dict:
    root = ET.fromstring(_decode_tally_xml(raw_bytes))

    company = (root.findtext(".//SVCURRENTCOMPANY") or "").strip() or "TEST2"

    units: list[dict] = []
    seen_units: set[str] = set()
    for u in root.findall(".//UNIT"):
        name = (u.attrib.get("NAME") or u.findtext("NAME") or "").strip()
        if not name or name in seen_units:
            continue
        seen_units.add(name)
        formal = (u.findtext("ORIGINALNAME") or name).strip()
        units.append({"name": name, "formal_name": formal, "aliases": []})

    party_ledgers: list[dict] = []
    seen_parties: set[str] = set()
    trade_ledgers: dict[str, str] = {}

    for led in root.findall(".//LEDGER"):
        name = (led.attrib.get("NAME") or led.findtext("NAME") or "").strip()
        parent = (led.findtext("PARENT") or "").strip()
        if not name:
            continue
        aliases = [
            a.text.strip()
            for a in led.findall(".//LANGUAGENAME.LIST/NAME.LIST/NAME")
            if a.text and a.text.strip() and a.text.strip() != name
        ]
        p_low = parent.lower()
        if p_low in PARTY_PARENTS and name not in seen_parties:
            seen_parties.add(name)
            party_ledgers.append({"name": name, "parent": parent, "aliases": aliases})
        elif p_low == "purchase accounts" and "Purchase" not in trade_ledgers:
            trade_ledgers["Purchase"] = name
        elif p_low == "sales accounts" and "Sales" not in trade_ledgers:
            trade_ledgers["Sales"] = name

    stock_items: list[dict] = []
    seen_items: set[str] = set()
    for item in root.findall(".//STOCKITEM"):
        name = (item.attrib.get("NAME") or item.findtext("NAME") or "").strip()
        if not name or name in seen_items:
            continue
        seen_items.add(name)
        unit = (item.findtext("BASEUNITS") or "Nos").strip() or "Nos"
        aliases = [
            a.text.strip()
            for a in item.findall(".//LANGUAGENAME.LIST/NAME.LIST/NAME")
            if a.text and a.text.strip() and a.text.strip() != name
        ]
        part_no = (item.findtext("PARTNO") or "").strip()
        if part_no and part_no not in aliases and part_no != name:
            aliases.append(part_no)
        stock_items.append({"name": name, "unit": unit, "aliases": aliases})

    return {
        "company_name": company,
        "party_ledgers": party_ledgers,
        "trade_ledgers": trade_ledgers or {"Purchase": "Purchase Account", "Sales": "Sales Account"},
        "units": units,
        "stock_items": stock_items,
    }


def merge_into_masters_json(
    xml_bytes: bytes,
    masters_path: Path = DEFAULT_MASTERS_PATH,
    replace_existing: bool = False,
) -> dict:
    parsed = parse_tally_masters_xml(xml_bytes)
    if replace_existing or not masters_path.exists():
        merged = parsed
    else:
        existing = json.loads(masters_path.read_text(encoding="utf-8"))
        merged = {
            "company_name": parsed.get("company_name") or existing.get("company_name", "TEST2"),
            "party_ledgers": _merge_named_list(existing.get("party_ledgers", []), parsed["party_ledgers"]),
            "trade_ledgers": {**existing.get("trade_ledgers", {}), **parsed.get("trade_ledgers", {})},
            "units": _merge_named_list(existing.get("units", []), parsed["units"]),
            "stock_items": _merge_named_list(existing.get("stock_items", []), parsed["stock_items"]),
        }

    masters_path.write_text(json.dumps(merged, indent=2), encoding="utf-8")
    return {
        "company_name": merged["company_name"],
        "party_ledgers": len(merged["party_ledgers"]),
        "stock_items": len(merged["stock_items"]),
        "units": len(merged["units"]),
        "trade_ledgers": merged["trade_ledgers"],
    }


def _merge_named_list(existing: list[dict], incoming: list[dict]) -> list[dict]:
    by_key: dict[str, dict] = {item["name"].lower(): dict(item) for item in existing}
    for inc in incoming:
        k = inc["name"].lower()
        if k not in by_key:
            by_key[k] = dict(inc)
        else:
            prev_aliases = set(by_key[k].get("aliases", []))
            new_aliases = set(inc.get("aliases", []))
            by_key[k]["aliases"] = sorted(prev_aliases | new_aliases)
            for field in ("parent", "unit", "formal_name"):
                if inc.get(field):
                    by_key[k][field] = inc[field]
    return list(by_key.values())


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync TallyPrime All Masters XML into masters.json")
    parser.add_argument("xml_file", type=Path, help="Path to exported TallyPrime All Masters XML")
    parser.add_argument("--out", type=Path, default=DEFAULT_MASTERS_PATH, help="Output masters.json path")
    parser.add_argument("--replace", action="store_true", help="Replace masters.json instead of merging")
    args = parser.parse_args()

    summary = merge_into_masters_json(args.xml_file.read_bytes(), masters_path=args.out, replace_existing=args.replace)
    print("Synced masters:", summary)
    return 0


if __name__ == "__main__":
    sys.exit(main())
