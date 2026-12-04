"""
BOM-to-BOM Revision Comparator (Module 4).
Compares an Old BOM (Eski BOM) against a New BOM (Yeni BOM) to detect every revision change:
- RefDes-level changes:
  - KOD_DEGISIMI: Same RefDes changed Canias/stock code (critical HATA)
  - EKLENEN_REFDES: New RefDes added in New BOM (HATA)
  - SILINEN_REFDES: RefDes removed from Old BOM (HATA)
  - SMD_DURUM_DEGISIMI: Same RefDes switched between SMD and Non-SMD/Dummy/TH (HATA)
- Item/Stock-code-level changes:
  - EKLENEN_KALEM / SILINEN_KALEM: RefDes-less items (PCB, Krem Lehim, mechanical, etc.) added/removed (HATA)
  - MIKTAR_DEGISIMI: Quantity changed on RefDes-less items or without matching RefDes change (HATA)
  - MPN_DEGISIMI: Manufacturer Part Number changed on same Canias code (UYARI)
  - ACIKLAMA_DEGISIMI: Technical description changed on same Canias code (UYARI)
  - ALTERNATIF_DEGISIMI: Alternative 1 changed on same Canias code (BILGI)
Also builds a per-Canias-code summary and exports a colorized multi-sheet Excel report.
"""
import os
import re
from dataclasses import dataclass, field
from decimal import Decimal
from typing import Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .bom_parser import _format_decimal_qty, _parse_decimal_qty, load_canias_bom
from .matcher_pipeline import natural_sort_key
from .models import BomItem
from .spec_parser import clean_part_number


@dataclass
class BomComparisonDifference:
    """Represents a single detected difference between Old BOM and New BOM."""
    status: str         # 'HATA', 'UYARI', 'BILGI'
    scope: str          # 'Yerleşim Yeri' or 'Malzeme / Kalem'
    refdes: str         # e.g., 'C12', 'ST1L_R5', or 'R1, R2 (+5 adet)' / '-'
    canias_code: str    # Stock code (or 'ESKİ -> YENİ' for code changes)
    category: str       # 'KOD_DEGISIMI', 'EKLENEN_REFDES', 'SILINEN_REFDES', 'SMD_DURUM_DEGISIMI',
                        # 'EKLENEN_KALEM', 'SILINEN_KALEM', 'MIKTAR_DEGISIMI',
                        # 'MPN_DEGISIMI', 'ACIKLAMA_DEGISIMI', 'ALTERNATIF_DEGISIMI'
    detail: str
    old_value: str
    new_value: str
    item_no: str = "-"


@dataclass
class BomCodeChangeRow:
    """Stock-code level summary of changes between Old BOM and New BOM."""
    status: str         # 'EKLENDI', 'SILINDI', 'DEGISTI'
    canias_code: str
    is_smd: bool
    old_qty: str
    new_qty: str
    qty_delta: str
    added_refs: List[str] = field(default_factory=list)
    removed_refs: List[str] = field(default_factory=list)
    old_desc: str = ""
    new_desc: str = ""
    notes: str = ""


@dataclass
class BomComparisonSummary:
    """Summary KPI statistics for Old BOM vs New BOM comparison."""
    old_bom_name: str = "Eski BOM"
    new_bom_name: str = "Yeni BOM"
    only_smd: bool = False
    old_total_items: int = 0
    new_total_items: int = 0
    old_total_refdes: int = 0
    new_total_refdes: int = 0
    total_compared: int = 0
    unchanged_count: int = 0
    code_changed_count: int = 0
    added_count: int = 0
    removed_count: int = 0
    smd_status_changed_count: int = 0
    metadata_changed_count: int = 0
    error_count: int = 0
    warning_count: int = 0
    info_count: int = 0
    similarity_percent: float = 100.0
    differences: List[BomComparisonDifference] = field(default_factory=list)
    code_changes: List[BomCodeChangeRow] = field(default_factory=list)


def _norm_text(val: Optional[str]) -> str:
    """Normalizes whitespace for text comparison to avoid false positives."""
    if not val:
        return ""
    return re.sub(r"\s+", " ", str(val).strip())


def _norm_qty(val: Optional[str]) -> str:
    """Normalizes numeric quantity string (e.g., '10.00' and '10,0' -> '10')."""
    s = (val or "").strip()
    if not s:
        return ""
    d = _parse_decimal_qty(s)
    if d is not None:
        return _format_decimal_qty(d)
    return _norm_text(s)


def _format_qty_delta(old_q: str, new_q: str) -> str:
    d_old = _parse_decimal_qty(old_q)
    d_new = _parse_decimal_qty(new_q)
    if d_old is None and d_new is None:
        return "-"
    d_old = d_old or Decimal(0)
    d_new = d_new or Decimal(0)
    diff = d_new - d_old
    if diff == 0:
        return "0"
    sign = "+" if diff > 0 else ""
    return f"{sign}{_format_decimal_qty(diff)}"


def _format_ref_preview(refs: List[str], max_show: int = 4) -> str:
    if not refs:
        return "-"
    sorted_refs = sorted(refs, key=natural_sort_key)
    if len(sorted_refs) <= max_show:
        return ", ".join(sorted_refs)
    head = ", ".join(sorted_refs[:max_show])
    return f"{head} (+{len(sorted_refs) - max_show} adet)"


def _item_summary_label(item: BomItem, by_mpn: bool = False) -> str:
    """Short informative label for a BOM item value cell."""
    if by_mpn:
        primary = _norm_text(item.mpn) or (item.canias_code or "").strip() or "(Kodsuz)"
        code_tag = f" [{item.canias_code}]" if item.canias_code and item.canias_code.upper() != primary.upper() else ""
        desc_hint = ""
        if item.description:
            desc_hint = item.description[:60] + ("..." if len(item.description) > 60 else "")
        return f"{primary}{code_tag} | {desc_hint}" if desc_hint else f"{primary}{code_tag}"

    code = item.canias_code or item.mpn or "(Kodsuz)"
    spec_hint = ""
    if item.parsed_spec and item.parsed_spec.combined_spec:
        spec_hint = item.parsed_spec.combined_spec
    elif item.description:
        spec_hint = item.description[:60] + ("..." if len(item.description) > 60 else "")
    elif item.mpn and item.mpn != code:
        spec_hint = item.mpn
    if spec_hint:
        return f"{code} | {spec_hint}"
    return code


def _effective_item_key(item: BomItem, by_mpn: bool = False) -> str:
    """Stable identity key for a BOM item: Canias code by default, or MPN in cross-format CAD <-> Canias mode."""
    if by_mpn:
        mpn = _norm_text(item.mpn).upper()
        if mpn:
            return mpn
        code = (item.canias_code or "").strip().upper()
        if code:
            return code
        desc = _norm_text(item.description).upper()
        return f"DESC::{desc}" if desc else ""

    code = (item.canias_code or "").strip().upper()
    if code:
        return code
    mpn = _norm_text(item.mpn).upper()
    if mpn:
        return f"MPN::{mpn}"
    desc = _norm_text(item.description).upper()
    if desc:
        return f"DESC::{desc}"
    return ""


def _display_item_code(item: BomItem, by_mpn: bool = False) -> str:
    """Human-readable identifier shown in the Canias / Malzeme Kodu column."""
    if by_mpn:
        return _norm_text(item.mpn) or (item.canias_code or "").strip() or "-"
    return (item.canias_code or "").strip() or _norm_text(item.mpn) or "-"


def _qty_unit_changed(old_qty: str, old_unit: str, new_qty: str, new_unit: str) -> bool:
    """Compares normalized numeric quantity and (when present in both) measurement unit."""
    if old_qty != new_qty:
        return True
    ou = _norm_text(old_unit).upper()
    nu = _norm_text(new_unit).upper()
    if ou and nu and ou != nu:
        return True
    return False


def _smd_label(item: BomItem) -> str:
    if item.is_smd:
        return "SMD (Dizgili)"
    return f"SMD Dışı ({item.skip_reason or 'TH/Sarf/Dummy'})"


def _merge_item_no(old_no: str, new_no: str) -> str:
    o = (old_no or "").strip()
    n = (new_no or "").strip()
    if o and n:
        return o if o == n else f"Eski: {o} / Yeni: {n}"
    if o:
        return f"Eski: {o}"
    if n:
        return f"Yeni: {n}"
    return "-"


def compare_bom_items(
    old_items: List[BomItem],
    new_items: List[BomItem],
    old_bom_name: str = "Eski BOM",
    new_bom_name: str = "Yeni BOM",
    only_smd: bool = False
) -> BomComparisonSummary:
    """
    Compares two parsed BOM item lists (Old BOM vs New BOM) and produces a comprehensive
    BomComparisonSummary with RefDes-level diffs, item-level metadata diffs, and stock-code summaries.
    """
    filtered_old = [i for i in old_items if (not only_smd or i.is_smd)]
    filtered_new = [i for i in new_items if (not only_smd or i.is_smd)]

    # Build RefDes -> list of BomItems (sorted SMD first, then code)
    old_ref_map: Dict[str, List[BomItem]] = {}
    new_ref_map: Dict[str, List[BomItem]] = {}
    ref_display: Dict[str, str] = {}

    for item in filtered_old:
        for ref in item.designator_list:
            ru = ref.strip().upper()
            if not ru:
                continue
            ref_display.setdefault(ru, ref.strip())
            old_ref_map.setdefault(ru, []).append(item)

    for item in filtered_new:
        for ref in item.designator_list:
            ru = ref.strip().upper()
            if not ru:
                continue
            ref_display[ru] = ref.strip()
            new_ref_map.setdefault(ru, []).append(item)

    # Detect cross-format comparison (e.g., Customer/CAD BOM with MPN only vs Canias ERP BOM with Canias Code + MPN)
    old_codes_set = {(it.canias_code or "").strip().upper() for it in filtered_old if (it.canias_code or "").strip()}
    new_codes_set = {(it.canias_code or "").strip().upper() for it in filtered_new if (it.canias_code or "").strip()}
    old_mpns_set = {_norm_text(it.mpn).upper() for it in filtered_old if _norm_text(it.mpn)}
    new_mpns_set = {_norm_text(it.mpn).upper() for it in filtered_new if _norm_text(it.mpn)}

    compare_by_mpn = False
    if (bool(old_codes_set) != bool(new_codes_set)) and old_mpns_set and new_mpns_set:
        compare_by_mpn = True
    elif old_codes_set and new_codes_set:
        direct_overlap = len(old_codes_set & new_codes_set) / max(1, min(len(old_codes_set), len(new_codes_set)))
        cross_1 = len(old_codes_set & new_mpns_set) / max(1, min(len(old_codes_set), len(new_mpns_set))) if new_mpns_set else 0.0
        cross_2 = len(new_codes_set & old_mpns_set) / max(1, min(len(new_codes_set), len(old_mpns_set))) if old_mpns_set else 0.0
        if direct_overlap < 0.15 and max(cross_1, cross_2) >= 0.30:
            compare_by_mpn = True

    # Build code -> BomItem lookup (preferring SMD entry if code appears twice)
    def _build_code_map(items: List[BomItem]) -> Tuple[Dict[str, BomItem], Dict[str, BomItem]]:
        by_code: Dict[str, BomItem] = {}
        refless: Dict[str, BomItem] = {}
        for it in items:
            key = _effective_item_key(it, by_mpn=compare_by_mpn)
            if not key:
                continue
            if key not in by_code or (it.is_smd and not by_code[key].is_smd):
                by_code[key] = it
            if not it.designator_list:
                refless[key] = it
        # If a code also has designators in another row of the same BOM, don't treat it as refless
        for k in list(refless.keys()):
            if k in by_code and by_code[k].designator_list:
                del refless[k]
        return by_code, refless

    old_by_code, old_refless = _build_code_map(filtered_old)
    new_by_code, new_refless = _build_code_map(filtered_new)

    summary = BomComparisonSummary(
        old_bom_name=old_bom_name,
        new_bom_name=new_bom_name,
        only_smd=only_smd,
        old_total_items=len(old_by_code),
        new_total_items=len(new_by_code),
        old_total_refdes=len(old_ref_map),
        new_total_refdes=len(new_ref_map),
    )

    all_refs = sorted(set(old_ref_map.keys()) | set(new_ref_map.keys()), key=natural_sort_key)
    all_refless = sorted(set(old_refless.keys()) | set(new_refless.keys()), key=natural_sort_key)
    summary.total_compared = len(all_refs) + len(all_refless)

    # Track per-code RefDes additions, removals, and replacement relationships for Sheet 3
    code_added_refs: Dict[str, List[str]] = {}
    code_removed_refs: Dict[str, List[str]] = {}
    code_has_ref_diff: Set[str] = set()
    replaced_by_info: Dict[str, Tuple[str, str]] = {}   # old_key -> (new_code_disp, reason_tag)
    replaces_info: Dict[str, Tuple[str, str]] = {}      # new_key -> (old_code_disp, reason_tag)

    # 1. RefDes-level comparison
    for ru in all_refs:
        disp_ref = ref_display.get(ru, ru)
        o_items = old_ref_map.get(ru)
        n_items = new_ref_map.get(ru)

        if o_items and not n_items:
            o_primary = sorted(o_items, key=lambda x: (not x.is_smd, _effective_item_key(x, compare_by_mpn)))[0]
            c_key = _effective_item_key(o_primary, compare_by_mpn)
            if c_key:
                code_removed_refs.setdefault(c_key, []).append(disp_ref)
                code_has_ref_diff.add(c_key)

            summary.removed_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Yerleşim Yeri",
                refdes=disp_ref,
                canias_code=_display_item_code(o_primary, compare_by_mpn),
                category="SILINEN_REFDES",
                detail="Eski BOM'da mevcut olan bu yerleşim yeri Yeni BOM'dan kaldırılmış / silinmiş!",
                old_value=_item_summary_label(o_primary, compare_by_mpn),
                new_value="Yeni BOM'da Yok",
                item_no=_merge_item_no(o_primary.item_no, "")
            ))
            continue

        if n_items and not o_items:
            n_primary = sorted(n_items, key=lambda x: (not x.is_smd, _effective_item_key(x, compare_by_mpn)))[0]
            c_key = _effective_item_key(n_primary, compare_by_mpn)
            if c_key:
                code_added_refs.setdefault(c_key, []).append(disp_ref)
                code_has_ref_diff.add(c_key)

            summary.added_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Yerleşim Yeri",
                refdes=disp_ref,
                canias_code=_display_item_code(n_primary, compare_by_mpn),
                category="EKLENEN_REFDES",
                detail="Eski BOM'da bulunmayan yeni yerleşim yeri Yeni BOM'a eklenmiş.",
                old_value="Eski BOM'da Yok",
                new_value=_item_summary_label(n_primary, compare_by_mpn),
                item_no=_merge_item_no("", n_primary.item_no)
            ))
            continue

        # Present in both Old and New BOM
        o_sorted = sorted(o_items, key=lambda x: (not x.is_smd, _effective_item_key(x, compare_by_mpn)))
        n_sorted = sorted(n_items, key=lambda x: (not x.is_smd, _effective_item_key(x, compare_by_mpn)))
        o_primary = o_sorted[0]
        n_primary = n_sorted[0]

        old_keys = sorted({_effective_item_key(it, compare_by_mpn) for it in o_sorted if _effective_item_key(it, compare_by_mpn)})
        new_keys = sorted({_effective_item_key(it, compare_by_mpn) for it in n_sorted if _effective_item_key(it, compare_by_mpn)})

        if old_keys != new_keys:
            for c in old_keys:
                if c not in new_keys:
                    code_removed_refs.setdefault(c, []).append(disp_ref)
                    code_has_ref_diff.add(c)
            for c in new_keys:
                if c not in old_keys:
                    code_added_refs.setdefault(c, []).append(disp_ref)
                    code_has_ref_diff.add(c)

            summary.code_changed_count += 1
            summary.error_count += 1
            extra_notes = []
            reason_tag = ""
            o_alts = {
                _norm_text(o_primary.alt1).upper(),
                _norm_text(getattr(o_primary, "alt2", "")).upper(),
            } - {""}
            n_alts = {
                _norm_text(n_primary.alt1).upper(),
                _norm_text(getattr(n_primary, "alt2", "")).upper(),
            } - {""}
            n_code_up = (n_primary.canias_code or "").strip().upper()
            o_code_up = (o_primary.canias_code or "").strip().upper()
            if n_code_up and n_code_up in o_alts:
                reason_tag = "onaylı alternatif"
                extra_notes.append("Not: Yeni kod Eski BOM'da onaylı Alternatif olarak tanımlıydı")
            elif o_code_up and o_code_up in n_alts:
                reason_tag = "onaylı alternatif"
                extra_notes.append("Not: Eski kod Yeni BOM'da onaylı Alternatif olarak tanımlı")
            elif compare_by_mpn:
                core_old = clean_part_number(o_primary.mpn).upper()
                core_new = clean_part_number(n_primary.mpn).upper()
                if core_old and core_new and core_old == core_new:
                    reason_tag = f"çekirdek MPN aynı: {core_old}"
                    extra_notes.append(f"Çekirdek MPN aynı ({core_old}), ancak müşteri/tedarikçi kodu farklı")

            o_key_p = _effective_item_key(o_primary, compare_by_mpn)
            n_key_p = _effective_item_key(n_primary, compare_by_mpn)
            if o_key_p and n_key_p and o_key_p != n_key_p:
                replaced_by_info[o_key_p] = (_display_item_code(n_primary, compare_by_mpn), reason_tag)
                replaces_info[n_key_p] = (_display_item_code(o_primary, compare_by_mpn), reason_tag)

            if o_primary.is_smd != n_primary.is_smd:
                extra_notes.append(f"SMD durumu değişti: {_smd_label(o_primary)} -> {_smd_label(n_primary)}")

            note_suffix = f" ({'; '.join(extra_notes)})" if extra_notes else ""
            base_detail = (
                "Aynı yerleşim yerinde Üretici Kodu (MPN) / malzeme farklı!"
                if compare_by_mpn
                else "Aynı yerleşim yerinde malzeme (Canias) kodu değişmiş!"
            )

            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Yerleşim Yeri",
                refdes=disp_ref,
                canias_code=f"{_display_item_code(o_primary, compare_by_mpn)} -> {_display_item_code(n_primary, compare_by_mpn)}",
                category="KOD_DEGISIMI",
                detail=f"{base_detail}{note_suffix}",
                old_value=_item_summary_label(o_primary, compare_by_mpn),
                new_value=_item_summary_label(n_primary, compare_by_mpn),
                item_no=_merge_item_no(o_primary.item_no, n_primary.item_no)
            ))
        elif o_primary.is_smd != n_primary.is_smd:
            c_key = _effective_item_key(n_primary, compare_by_mpn)
            if c_key:
                code_has_ref_diff.add(c_key)
            summary.smd_status_changed_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Yerleşim Yeri",
                refdes=disp_ref,
                canias_code=_display_item_code(n_primary, compare_by_mpn),
                category="SMD_DURUM_DEGISIMI",
                detail="Malzeme kodu aynı ancak SMD / Dizgi durumu değişmiş!",
                old_value=_smd_label(o_primary),
                new_value=_smd_label(n_primary),
                item_no=_merge_item_no(o_primary.item_no, n_primary.item_no)
            ))
        else:
            summary.unchanged_count += 1

    # 2. RefDes-less items comparison (PCB, Krem Lehim, Etiket, Mechanical, or RefDes-less BOMs)
    for key in all_refless:
        o_it = old_refless.get(key)
        n_it = new_refless.get(key)

        if o_it and not n_it:
            summary.removed_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Malzeme / Kalem",
                refdes="-",
                canias_code=_display_item_code(o_it, compare_by_mpn),
                category="SILINEN_KALEM",
                detail="Yerleşim yeri bulunmayan bu BOM kalemi (PCB/Sarf/Mekanik vb.) Yeni BOM'dan silinmiş.",
                old_value=f"{_item_summary_label(o_it, compare_by_mpn)} | Miktar: {o_it.quantity} {o_it.quantity_unit}".strip(),
                new_value="Yeni BOM'da Yok",
                item_no=_merge_item_no(o_it.item_no, "")
            ))
            continue

        if n_it and not o_it:
            summary.added_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Malzeme / Kalem",
                refdes="-",
                canias_code=_display_item_code(n_it, compare_by_mpn),
                category="EKLENEN_KALEM",
                detail="Yeni BOM'a yerleşim yeri bulunmayan yeni bir kalem (PCB/Sarf/Mekanik vb.) eklenmiş.",
                old_value="Eski BOM'da Yok",
                new_value=f"{_item_summary_label(n_it, compare_by_mpn)} | Miktar: {n_it.quantity} {n_it.quantity_unit}".strip(),
                item_no=_merge_item_no("", n_it.item_no)
            ))
            continue

        # Present in both RefDes-less sets -> check quantity & unit
        o_qty = _norm_qty(o_it.quantity)
        n_qty = _norm_qty(n_it.quantity)
        if _qty_unit_changed(o_qty, o_it.quantity_unit, n_qty, n_it.quantity_unit):
            summary.metadata_changed_count += 1
            summary.error_count += 1
            summary.differences.append(BomComparisonDifference(
                status="HATA",
                scope="Malzeme / Kalem",
                refdes="-",
                canias_code=_display_item_code(n_it, compare_by_mpn),
                category="MIKTAR_DEGISIMI",
                detail="Malzeme miktarı veya birimi Eski BOM ile Yeni BOM arasında farklı!",
                old_value=f"{o_qty or '-'} {o_it.quantity_unit}".strip(),
                new_value=f"{n_qty or '-'} {n_it.quantity_unit}".strip(),
                item_no=_merge_item_no(o_it.item_no, n_it.item_no)
            ))
        else:
            summary.unchanged_count += 1

    # 3. Same-Code Metadata Comparison (MPN, Description, Alternative, Unexpected Qty Change)
    common_codes = sorted(set(old_by_code.keys()) & set(new_by_code.keys()), key=natural_sort_key)
    code_metadata_notes: Dict[str, List[str]] = {}
    old_has_alt1 = any(_norm_text(it.alt1) for it in filtered_old)
    new_has_alt1 = any(_norm_text(it.alt1) for it in filtered_new)
    compare_alt1 = old_has_alt1 and new_has_alt1
    old_has_alt2 = any(_norm_text(getattr(it, "alt2", "")) for it in filtered_old)
    new_has_alt2 = any(_norm_text(getattr(it, "alt2", "")) for it in filtered_new)
    compare_alt2 = old_has_alt2 and new_has_alt2
    item_level_issue_count = 0

    for key in common_codes:
        o_it = old_by_code[key]
        n_it = new_by_code[key]
        affected_refs_lbl = _format_ref_preview(n_it.designator_list or o_it.designator_list)
        item_no_lbl = _merge_item_no(o_it.item_no, n_it.item_no)
        disp_code = _display_item_code(n_it, compare_by_mpn)

        # 3a. Quantity / Unit integrity check on RefDes-bearing items
        if key not in all_refless:
            o_qty = _norm_qty(o_it.quantity)
            n_qty = _norm_qty(n_it.quantity)
            d_old = _parse_decimal_qty(o_qty)
            d_new = _parse_decimal_qty(n_qty)
            added_r = code_added_refs.get(key, [])
            removed_r = code_removed_refs.get(key, [])

            qty_issue_detail = None
            if key not in code_has_ref_diff:
                if o_qty and n_qty and _qty_unit_changed(o_qty, o_it.quantity_unit, n_qty, n_it.quantity_unit):
                    qty_issue_detail = "Yerleşim yerleri aynı kalmasına rağmen kalemin toplam miktarı veya birimi değişmiş!"
            elif added_r and not removed_r and d_old is not None and d_new is not None and d_new <= d_old:
                qty_issue_detail = f"Bu koda {len(added_r)} yeni yerleşim yeri eklenmesine rağmen toplam miktar artırılmamış!"
            elif removed_r and not added_r and d_old is not None and d_new is not None and d_new >= d_old:
                qty_issue_detail = f"Bu koddan {len(removed_r)} yerleşim yeri silinmesine rağmen toplam miktar azaltılmamış!"

            if qty_issue_detail:
                summary.metadata_changed_count += 1
                summary.error_count += 1
                item_level_issue_count += 1
                code_metadata_notes.setdefault(key, []).append(f"Miktar: {o_qty} -> {n_qty}")
                summary.differences.append(BomComparisonDifference(
                    status="HATA",
                    scope="Malzeme / Kalem",
                    refdes=affected_refs_lbl,
                    canias_code=disp_code,
                    category="MIKTAR_DEGISIMI",
                    detail=qty_issue_detail,
                    old_value=f"{o_qty} {o_it.quantity_unit}".strip(),
                    new_value=f"{n_qty} {n_it.quantity_unit}".strip(),
                    item_no=item_no_lbl
                ))

        # 3b. MPN change
        o_mpn = _norm_text(o_it.mpn)
        n_mpn = _norm_text(n_it.mpn)
        if o_mpn.upper() != n_mpn.upper():
            summary.metadata_changed_count += 1
            summary.warning_count += 1
            item_level_issue_count += 1
            code_metadata_notes.setdefault(key, []).append("Üretici Kodu (MPN) değişti")
            summary.differences.append(BomComparisonDifference(
                status="UYARI",
                scope="Malzeme / Kalem",
                refdes=affected_refs_lbl,
                canias_code=disp_code,
                category="MPN_DEGISIMI",
                detail="Aynı Canias kodunun Üretici Kodu (MPN) bilgisinde değişiklik var.",
                old_value=o_mpn or "(Boş)",
                new_value=n_mpn or "(Boş)",
                item_no=item_no_lbl
            ))

        # 3c. Description change
        o_desc = _norm_text(o_it.description)
        n_desc = _norm_text(n_it.description)
        if o_desc != n_desc:
            summary.metadata_changed_count += 1
            summary.warning_count += 1
            item_level_issue_count += 1
            code_metadata_notes.setdefault(key, []).append("Açıklama değişti")
            summary.differences.append(BomComparisonDifference(
                status="UYARI",
                scope="Malzeme / Kalem",
                refdes=affected_refs_lbl,
                canias_code=disp_code,
                category="ACIKLAMA_DEGISIMI",
                detail="Aynı Canias kodunun teknik açıklama / tanım metni güncellenmiş.",
                old_value=o_desc or "(Boş)",
                new_value=n_desc or "(Boş)",
                item_no=item_no_lbl
            ))

        # 3d. Alternative 1 / 2 change (only when both BOMs actually include Alternative column data)
        if compare_alt1:
            o_alt = _norm_text(o_it.alt1)
            n_alt = _norm_text(n_it.alt1)
            if o_alt.upper() != n_alt.upper():
                summary.metadata_changed_count += 1
                summary.info_count += 1
                item_level_issue_count += 1
                code_metadata_notes.setdefault(key, []).append("Alternatif 1 değişti")
                summary.differences.append(BomComparisonDifference(
                    status="BILGI",
                    scope="Malzeme / Kalem",
                    refdes=affected_refs_lbl,
                    canias_code=disp_code,
                    category="ALTERNATIF_DEGISIMI",
                    detail="Aynı Canias kodunun Alternatif 1 malzeme bilgisi güncellenmiş.",
                    old_value=o_alt or "(Boş)",
                    new_value=n_alt or "(Boş)",
                    item_no=item_no_lbl
                ))

        if compare_alt2:
            o_alt2 = _norm_text(getattr(o_it, "alt2", ""))
            n_alt2 = _norm_text(getattr(n_it, "alt2", ""))
            if o_alt2.upper() != n_alt2.upper():
                summary.metadata_changed_count += 1
                summary.info_count += 1
                item_level_issue_count += 1
                code_metadata_notes.setdefault(key, []).append("Alternatif 2 değişti")
                summary.differences.append(BomComparisonDifference(
                    status="BILGI",
                    scope="Malzeme / Kalem",
                    refdes=affected_refs_lbl,
                    canias_code=disp_code,
                    category="ALTERNATIF_DEGISIMI",
                    detail="Aynı Canias kodunun Alternatif 2 malzeme bilgisi güncellenmiş.",
                    old_value=o_alt2 or "(Boş)",
                    new_value=n_alt2 or "(Boş)",
                    item_no=item_no_lbl
                ))

    # 4. Build Stock-Code Level Summary (for Sheet 3 & API overview)
    all_codes = sorted(set(old_by_code.keys()) | set(new_by_code.keys()), key=natural_sort_key)
    for key in all_codes:
        o_it = old_by_code.get(key)
        n_it = new_by_code.get(key)
        added_r = sorted(code_added_refs.get(key, []), key=natural_sort_key)
        removed_r = sorted(code_removed_refs.get(key, []), key=natural_sort_key)
        notes = list(code_metadata_notes.get(key, []))

        if o_it and not n_it:
            note_txt = "Malzeme Yeni BOM'dan tamamen kaldırıldı"
            if key in replaced_by_info:
                new_disp, reason_tag = replaced_by_info[key]
                tag_lbl = f" ({reason_tag})" if reason_tag else ""
                note_txt = f"Yeni BOM'da {new_disp} ile değiştirildi{tag_lbl}"
            summary.code_changes.append(BomCodeChangeRow(
                status="SILINDI",
                canias_code=_display_item_code(o_it, compare_by_mpn),
                is_smd=o_it.is_smd,
                old_qty=_norm_qty(o_it.quantity) or str(len(o_it.designator_list)),
                new_qty="0",
                qty_delta=_format_qty_delta(o_it.quantity or str(len(o_it.designator_list)), "0"),
                added_refs=[],
                removed_refs=sorted(o_it.designator_list, key=natural_sort_key),
                old_desc=o_it.description,
                new_desc="",
                notes=note_txt
            ))
        elif n_it and not o_it:
            note_txt = "Yeni BOM'a eklendi"
            if key in replaces_info:
                old_disp, reason_tag = replaces_info[key]
                tag_lbl = f" ({reason_tag})" if reason_tag else ""
                note_txt = f"Eski BOM'daki {old_disp} yerine geçti{tag_lbl}"
            summary.code_changes.append(BomCodeChangeRow(
                status="EKLENDI",
                canias_code=_display_item_code(n_it, compare_by_mpn),
                is_smd=n_it.is_smd,
                old_qty="0",
                new_qty=_norm_qty(n_it.quantity) or str(len(n_it.designator_list)),
                qty_delta=_format_qty_delta("0", n_it.quantity or str(len(n_it.designator_list))),
                added_refs=sorted(n_it.designator_list, key=natural_sort_key),
                removed_refs=[],
                old_desc="",
                new_desc=n_it.description,
                notes=note_txt
            ))
        else:
            o_q = _norm_qty(o_it.quantity) or str(len(o_it.designator_list))
            n_q = _norm_qty(n_it.quantity) or str(len(n_it.designator_list))
            delta = _format_qty_delta(o_q, n_q)
            if added_r or removed_r or delta != "0" or notes or (o_it.is_smd != n_it.is_smd):
                if o_it.is_smd != n_it.is_smd:
                    notes.append(f"SMD: {_smd_label(o_it)} -> {_smd_label(n_it)}")
                summary.code_changes.append(BomCodeChangeRow(
                    status="DEGISTI",
                    canias_code=_display_item_code(n_it, compare_by_mpn),
                    is_smd=n_it.is_smd,
                    old_qty=o_q,
                    new_qty=n_q,
                    qty_delta=delta,
                    added_refs=added_r,
                    removed_refs=removed_r,
                    old_desc=o_it.description,
                    new_desc=n_it.description,
                    notes="; ".join(notes) if notes else "Yerleşim yeri / miktar güncellendi"
                ))

    # Calculate similarity / match percentage (strict invariant: 100.0% iff 0 differences)
    denom = summary.total_compared + item_level_issue_count
    if denom > 0:
        raw_sim = round((summary.unchanged_count / denom) * 100, 2)
        if summary.differences and raw_sim >= 100.0:
            raw_sim = 99.99
        summary.similarity_percent = raw_sim
    else:
        summary.similarity_percent = 100.0

    # Sort differences: HATA first, then UYARI, then BILGI; naturally by RefDes/code within each group
    sev_order = {"HATA": 0, "UYARI": 1, "BILGI": 2}
    summary.differences.sort(
        key=lambda d: (sev_order.get(d.status, 9), d.category, natural_sort_key(d.refdes), natural_sort_key(d.canias_code))
    )

    return summary


def compare_boms(
    old_bom_path: str,
    new_bom_path: str,
    only_smd: bool = False,
    old_bom_name: Optional[str] = None,
    new_bom_name: Optional[str] = None
) -> BomComparisonSummary:
    """
    Loads Old BOM and New BOM from disk (.xlsx or .csv) and compares them.
    """
    old_items, _, _ = load_canias_bom(old_bom_path)
    new_items, _, _ = load_canias_bom(new_bom_path)

    if not old_items:
        raise ValueError(f"Eski BOM dosyasında okunabilir malzeme satırı bulunamadı: {old_bom_name or os.path.basename(old_bom_path)}")
    if not new_items:
        raise ValueError(f"Yeni BOM dosyasında okunabilir malzeme satırı bulunamadı: {new_bom_name or os.path.basename(new_bom_path)}")

    return compare_bom_items(
        old_items=old_items,
        new_items=new_items,
        old_bom_name=old_bom_name or os.path.basename(old_bom_path),
        new_bom_name=new_bom_name or os.path.basename(new_bom_path),
        only_smd=only_smd,
    )


def export_bom_comparison_report(
    summary: BomComparisonSummary,
    output_path: str,
    project_name: str = "BOM_Karsilastirma"
) -> str:
    """
    Generates a colorized, multi-sheet Excel report for Old BOM vs New BOM comparison:
    - Sheet 1: Karşılaştırma Özeti (KPI Dashboard)
    - Sheet 2: Fark Detayları (RefDes & Metadata changes)
    - Sheet 3: Malzeme Kodu Bazlı Özet (Stock-code qty & placement delta)
    """
    wb = openpyxl.Workbook()

    border_thin = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    # -------------------------------------------------------------
    # Sheet 1: Dashboard
    # -------------------------------------------------------------
    ws_dash = wb.active
    ws_dash.title = "Karşılaştırma Özeti"
    ws_dash.views.sheetView[0].showGridLines = True

    ws_dash.merge_cells("A1:F2")
    title_cell = ws_dash["A1"]
    title_cell.value = f"ESKİ BOM <-> YENİ BOM REVİZYON KARŞILAŞTIRMA RAPORU ({project_name})"
    title_cell.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    kpis = [
        ("Eski BOM Dosyası", summary.old_bom_name, "F1F5F9"),
        ("Yeni BOM Dosyası", summary.new_bom_name, "F1F5F9"),
        ("Karşılaştırma Kapsamı", "Yalnızca SMD Kalemler" if summary.only_smd else "Tüm BOM Kalemleri (SMD + TH + Sarf)", "F1F5F9"),
        ("Eski BOM (Kalem / RefDes)", f"{summary.old_total_items} Kalem / {summary.old_total_refdes} RefDes", "D9E1F2"),
        ("Yeni BOM (Kalem / RefDes)", f"{summary.new_total_items} Kalem / {summary.new_total_refdes} RefDes", "D9E1F2"),
        ("Toplam Karşılaştırılan Birim", summary.total_compared, "D9E1F2"),
        ("Birebir Aynı / Değişmeyen", summary.unchanged_count, "E2EFDA"),
        ("Genel Uyum / Doğruluk Oranı", f"%{summary.similarity_percent}", "E2EFDA" if summary.similarity_percent == 100.0 else "D9E1F2"),
        ("Malzeme (Canias) Kodu Değişen RefDes", summary.code_changed_count, "FCE4D6" if summary.code_changed_count else "E2EFDA"),
        ("Yeni Eklenen (RefDes / Kalem)", summary.added_count, "FCE4D6" if summary.added_count else "E2EFDA"),
        ("Silinen / Kaldırılan (RefDes / Kalem)", summary.removed_count, "F8CBAD" if summary.removed_count else "E2EFDA"),
        ("SMD / Dizgi Durumu Değişen", summary.smd_status_changed_count, "FCE4D6" if summary.smd_status_changed_count else "E2EFDA"),
        ("MPN / Açıklama / Miktar Değişikliği", summary.metadata_changed_count, "FFF2CC" if summary.metadata_changed_count else "E2EFDA"),
    ]

    for idx, (label, val, col_hex) in enumerate(kpis, start=4):
        lbl_cell = ws_dash.cell(row=idx, column=2, value=label)
        lbl_cell.font = Font(name="Calibri", size=11, bold=True)
        val_cell = ws_dash.cell(row=idx, column=4, value=val)
        val_cell.font = Font(name="Calibri", size=11, bold=True)
        val_cell.alignment = Alignment(horizontal="center")
        val_cell.fill = PatternFill(start_color=col_hex, end_color=col_hex, fill_type="solid")
        val_cell.border = border_thin

    ws_dash.column_dimensions["B"].width = 38
    ws_dash.column_dimensions["C"].width = 4
    ws_dash.column_dimensions["D"].width = 38

    # -------------------------------------------------------------
    # Sheet 2: Detailed Differences
    # -------------------------------------------------------------
    ws_det = wb.create_sheet(title="Fark Detayları")
    ws_det.views.sheetView[0].showGridLines = True

    det_headers = [
        "Durum", "Kapsam", "Yerleşim Yeri", "Canias / Malzeme Kodu",
        "Kategori", "Değişiklik / Fark Açıklaması", "Eski BOM Değeri", "Yeni BOM Değeri", "Kalem No"
    ]
    ws_det.append(det_headers)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col_num in range(1, len(det_headers) + 1):
        c = ws_det.cell(row=1, column=col_num)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    fill_error = PatternFill(start_color="FCE8E6", end_color="FCE8E6", fill_type="solid")
    font_error = Font(color="C5221F", bold=True)
    fill_warn = PatternFill(start_color="FEF7E0", end_color="FEF7E0", fill_type="solid")
    font_warn = Font(color="B06000", bold=True)
    fill_info = PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid")
    font_info = Font(color="1A73E8", bold=True)

    for diff in summary.differences:
        ws_det.append([
            diff.status,
            diff.scope,
            diff.refdes,
            diff.canias_code,
            diff.category,
            diff.detail,
            diff.old_value,
            diff.new_value,
            diff.item_no,
        ])
        cur_r = ws_det.max_row
        scell = ws_det.cell(row=cur_r, column=1)
        if diff.status == "HATA":
            scell.fill = fill_error
            scell.font = font_error
        elif diff.status == "UYARI":
            scell.fill = fill_warn
            scell.font = font_warn
        else:
            scell.fill = fill_info
            scell.font = font_info

    for col in ws_det.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_det.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 50)

    ws_det.auto_filter.ref = ws_det.dimensions
    ws_det.freeze_panes = "A2"

    # -------------------------------------------------------------
    # Sheet 3: Stock-Code Level Summary
    # -------------------------------------------------------------
    ws_code = wb.create_sheet(title="Malzeme Kodu Özeti")
    ws_code.views.sheetView[0].showGridLines = True

    code_headers = [
        "Durum", "Canias / Malzeme Kodu", "SMD?", "Eski Miktar", "Yeni Miktar",
        "Miktar Farkı", "Eklenen Yerleşim Yerleri", "Silinen Yerleşim Yerleri",
        "Notlar", "Eski Açıklama", "Yeni Açıklama"
    ]
    ws_code.append(code_headers)
    for col_num in range(1, len(code_headers) + 1):
        c = ws_code.cell(row=1, column=col_num)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    fill_added = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    font_added = Font(color="15803D", bold=True)

    for row in summary.code_changes:
        ws_code.append([
            row.status,
            row.canias_code,
            "Evet" if row.is_smd else "Hayır",
            row.old_qty,
            row.new_qty,
            row.qty_delta,
            ", ".join(row.added_refs) if row.added_refs else "-",
            ", ".join(row.removed_refs) if row.removed_refs else "-",
            row.notes,
            row.old_desc or "-",
            row.new_desc or "-",
        ])
        cur_r = ws_code.max_row
        scell = ws_code.cell(row=cur_r, column=1)
        if row.status == "SILINDI":
            scell.fill = fill_error
            scell.font = font_error
        elif row.status == "EKLENDI":
            scell.fill = fill_added
            scell.font = font_added
        else:
            scell.fill = fill_warn
            scell.font = font_warn

    for col in ws_code.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_code.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    ws_code.auto_filter.ref = ws_code.dimensions
    ws_code.freeze_panes = "A2"

    wb.save(output_path)
    return output_path
