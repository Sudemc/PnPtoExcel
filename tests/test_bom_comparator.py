"""
Unit and API integration tests for Module 4: Old BOM <-> New BOM Revision Comparison.
"""
import os
import openpyxl
from fastapi.testclient import TestClient

from pp_to_excel.bom_comparator import compare_boms, export_bom_comparison_report
from pp_to_excel.web import app


def _write_bom_xlsx(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Kalem", "Ü. A. Klm. Tipi", "Ü.A Eleman Num.", "Üretici Kodu",
        "Miktar", "Miktar Br.", "Açıklama", "Alternatif 1", "Yerleşim Yeri"
    ])
    for r in rows:
        ws.append(r)
    wb.save(path)


def test_identical_boms_return_100_percent(tmp_path):
    rows = [
        [10, 2, "RESSS21002FC08AU-YG", "AC0603FR-0710KL", 2, "AD", "SMD 0603 Package, 10k, %1", "", "R1, R2"],
        [20, 2, "CAPSS21004C7KA0000GB-MT", "GCM188R71H104KA57D", 1, "AD", "SMD 0603 Package, 100nF, 50V", "", "C1"],
        [30, 2, "KRMLEHIM01", "SAC305", 5, "GR", "Krem Lehim Kursunsuz", "", ""],
    ]
    old_path = str(tmp_path / "old_bom.xlsx")
    new_path = str(tmp_path / "new_bom.xlsx")
    _write_bom_xlsx(old_path, rows)
    _write_bom_xlsx(new_path, rows)

    summary = compare_boms(old_path, new_path)
    assert summary.similarity_percent == 100.0
    assert summary.error_count == 0
    assert summary.warning_count == 0
    assert summary.info_count == 0
    assert summary.total_compared == 4  # R1, R2, C1 + KRMLEHIM01
    assert summary.unchanged_count == 4
    assert len(summary.differences) == 0
    assert len(summary.code_changes) == 0


def test_bom_comparator_detects_all_change_types_and_exports_excel(tmp_path):
    old_rows = [
        [10, 2, "RESSS21002FC08AU-YG", "AC0603FR-0710KL", 3, "AD", "SMD 0603 Package, 10k, %1", "ALT_OLD", "R1, R2, R3"],
        [20, 2, "CAPSS21004C7KA0000GB-MT", "GCM188R71H104KA57D", 2, "AD", "SMD 0603 Package, 100nF, 50V", "", "C1, C2"],
        [30, 2, "DIOSZ103Z22AC-PA", "BZT52-C4V7-AU", 1, "AD", "SMD SOD-123 Zener, 4.7V", "", "D1"],
        [40, 2, "KRMLEHIM01", "SAC305", 5, "GR", "Krem Lehim Kursunsuz", "", ""],
        [50, 2, "PCB_REV01", "PCB-V1", 1, "AD", "Çıplak PCB Kartı", "", "PCB"],
    ]
    new_rows = [
        # R2 removed, R1 & R3 kept; MPN, Description and Alt1 changed on same code!
        [10, 2, "RESSS21002FC08AU-YG", "RC0603FR-0710KL", 2, "AD", "SMD 0603 Package, 10k, %1, Rev2", "ALT_NEW", "R1, R3"],
        # C1 kept, C2 changed code to CAP_NEW, C3 added!
        [20, 2, "CAPSS21004C7KA0000GB-MT", "GCM188R71H104KA57D", 1, "AD", "SMD 0603 Package, 100nF, 50V", "", "C1"],
        [25, 2, "CAPSS22204C7KA0000GB-MT", "GCM188R71E224KA57D", 2, "AD", "SMD 0603 Package, 220nF, 25V", "", "C2, C3"],
        # D1 flipped from SMD to TH/Dummy (same code, non-SMD description)
        [30, 2, "DIOSZ103Z22AC-PA", "DUMMY", 1, "AD", "DUMMY COMPONENT", "", "D1"],
        # Solder paste quantity changed from 5 to 6.5
        [40, 2, "KRMLEHIM01", "SAC305", "6,5", "GR", "Krem Lehim Kursunsuz", "", ""],
        # PCB_REV01 removed, PCB_REV02 added
        [50, 2, "PCB_REV02", "PCB-V2", 1, "AD", "Çıplak PCB Kartı Rev2", "", "PCB"],
    ]

    old_path = str(tmp_path / "old_rev.xlsx")
    new_path = str(tmp_path / "new_rev.xlsx")
    _write_bom_xlsx(old_path, old_rows)
    _write_bom_xlsx(new_path, new_rows)

    summary = compare_boms(old_path, new_path, only_smd=False)

    cats = {(d.refdes, d.category) for d in summary.differences}
    assert ("C2", "KOD_DEGISIMI") in cats
    assert ("C3", "EKLENEN_REFDES") in cats
    assert ("R2", "SILINEN_REFDES") in cats
    assert ("D1", "SMD_DURUM_DEGISIMI") in cats
    assert ("-", "MIKTAR_DEGISIMI") in cats
    assert ("-", "SILINEN_KALEM") in cats
    assert ("-", "EKLENEN_KALEM") in cats

    all_cats = {d.category for d in summary.differences}
    assert "MPN_DEGISIMI" in all_cats
    assert "ACIKLAMA_DEGISIMI" in all_cats
    assert "ALTERNATIF_DEGISIMI" in all_cats

    assert summary.code_changed_count == 1
    assert summary.smd_status_changed_count == 1
    assert summary.unchanged_count == 3  # R1, R3, C1
    assert summary.similarity_percent < 100.0

    # Verify only_smd=True skips solder paste & PCB items
    summary_smd = compare_boms(old_path, new_path, only_smd=True)
    smd_cats = {d.category for d in summary_smd.differences}
    assert "EKLENEN_KALEM" not in smd_cats
    assert "SILINEN_KALEM" not in smd_cats
    assert "MIKTAR_DEGISIMI" not in smd_cats
    # D1 became Dummy in new_rows so in only_smd=True it appears as removed SMD RefDes
    assert ("D1", "SILINEN_REFDES") in {(d.refdes, d.category) for d in summary_smd.differences}

    # Verify Excel report export has all 3 sheets
    report_path = str(tmp_path / "bom_diff_report.xlsx")
    export_bom_comparison_report(summary, report_path, "TestProje")
    assert os.path.exists(report_path)
    wb = openpyxl.load_workbook(report_path)
    assert wb.sheetnames == ["Karşılaştırma Özeti", "Fark Detayları", "Malzeme Kodu Özeti"]
    assert wb["Fark Detayları"].max_row == len(summary.differences) + 1
    assert wb["Malzeme Kodu Özeti"].max_row == len(summary.code_changes) + 1


def test_compare_boms_web_api_and_download(tmp_path):
    old_rows = [
        [10, 2, "RES_10K", "MPN1", 2, "AD", "SMD 0603 10k %1", "", "R1, R2"],
    ]
    new_rows = [
        [10, 2, "RES_10K", "MPN1", 1, "AD", "SMD 0603 10k %1", "", "R1"],
        [20, 2, "RES_20K", "MPN2", 1, "AD", "SMD 0603 20k %1", "", "R2"],
    ]
    old_path = str(tmp_path / "api_old.xlsx")
    new_path = str(tmp_path / "api_new.xlsx")
    _write_bom_xlsx(old_path, old_rows)
    _write_bom_xlsx(new_path, new_rows)

    client = TestClient(app)

    # Check UI includes Module 4 tab
    index_resp = client.get("/")
    assert index_resp.status_code == 200
    assert "tab-bom-compare" in index_resp.text
    assert "/api/compare-boms" in index_resp.text

    with open(old_path, "rb") as f_old, open(new_path, "rb") as f_new:
        resp = client.post(
            "/api/compare-boms",
            files={
                "old_bom_file": ("api_old.xlsx", f_old, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                "new_bom_file": ("api_new.xlsx", f_new, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            },
            data={"only_smd": "false", "project_name": "API_Test"},
        )

    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert data["summary"]["similarity_percent"] == 50.0
    assert data["summary"]["unchanged_count"] == 1
    assert data["summary"]["code_changed_count"] == 1
    assert len(data["differences"]) == 1
    assert data["differences"][0]["refdes"] == "R2"
    assert data["differences"][0]["category"] == "KOD_DEGISIMI"

    # Download generated Excel report
    dl_resp = client.get(f"/api/download/{data['job_id']}/bom_compare_report")
    assert dl_resp.status_code == 200
    assert len(dl_resp.content) > 1000


def test_asymmetric_alt_columns_and_apostrophe_refdes(tmp_path):
    """
    Regression test for real-world BOMs where:
    - Old BOM has 10 columns (including Alternatif 1 & Alternatif 2),
    - New BOM has 8 columns (no Alternatif columns at all),
    - A RefDes contains a stray Excel leading apostrophe ('T1L_D2),
    - A stock code transitions to its Old BOM Alternatif 1,
    - Multi-line same stock code has a quantity correction (20+16 -> 20+14).
    """
    old_csv = tmp_path / "old_10col.csv"
    new_csv = tmp_path / "new_8col.csv"

    old_csv.write_text(
        "Kalem,Ü. A. Klm. Tipi,Ü.A Eleman Num.,Üretici Kodu,Miktar,Miktar Br.,Açıklama,Alternatif 1,Alternatif 2,Yerleşim Yeri\n"
        '10,2,CAP_A,MPN_A,2,AD,"SMD 0603 100nF",ALT_CAP_A,,"C1, C2"\n'
        '120,2,DIOSZS6R7AC-ST,SM4T82CAY,2,AD,"SMD DO-214AC, Tvs",DIOST46N8AE-FK,,"ST1L_D2, \'T1L_D2"\n'
        '230,2,RES_10K,MPN_R,2,AD,"SMD 0603 10k %1",,,"R1, R2"\n'
        '420,2,RES_10K,MPN_R,4,AD,"SMD 0603 10k %1",,,"R3, R4"\n',
        encoding="utf-8"
    )
    new_csv.write_text(
        "Kalem,Ü. A. Klm. Tipi,Ü.A Eleman Num.,Üretici Kodu,Miktar,Miktar Br.,Açıklama,Yerleşim Yeri\n"
        '10,2,CAP_A,MPN_A,2,AD,"SMD 0603 100nF","C1, C2"\n'
        '120,2,DIOST46N8AE-FK,4E42000056(SM4T82CAY),2,AD,"SMD SMA(DO-214AC), Tvs","ST1L_D2, \'T1L_D2"\n'
        '230,2,RES_10K,MPN_R,2,AD,"SMD 0603 10k %1","R1, R2"\n'
        '420,2,RES_10K,MPN_R,2,AD,"SMD 0603 10k %1","R3, R4"\n',
        encoding="utf-8"
    )

    summary = compare_boms(str(old_csv), str(new_csv))
    # Zero false ALTERNATIF_DEGISIMI when one BOM omits Alternatif columns
    assert all(d.category != "ALTERNATIF_DEGISIMI" for d in summary.differences)
    assert summary.info_count == 0
    assert summary.warning_count == 0

    # Clean apostrophe stripping: 'T1L_D2 -> T1L_D2
    code_diffs = [d for d in summary.differences if d.category == "KOD_DEGISIMI"]
    assert {d.refdes for d in code_diffs} == {"ST1L_D2", "T1L_D2"}
    assert all("onaylı Alternatif" in d.detail for d in code_diffs)

    # Quantity correction caught on merged multi-row stock code (6 -> 4)
    qty_diffs = [d for d in summary.differences if d.category == "MIKTAR_DEGISIMI"]
    assert len(qty_diffs) == 1
    assert qty_diffs[0].old_value == "6 AD"
    assert qty_diffs[0].new_value == "4 AD"

    # Sheet 3 cross-link note explains approved alternative replacement
    notes_by_code = {c.canias_code: c.notes for c in summary.code_changes}
    assert "onaylı alternatif" in notes_by_code["DIOSZS6R7AC-ST"]
    assert "onaylı alternatif" in notes_by_code["DIOST46N8AE-FK"]


def test_turkish_semicolon_csv_with_commas_and_banner_and_footer(tmp_path):
    """
    Tests:
    - Semicolon-delimited Turkish Excel CSV where descriptions & RefDes contain many commas.
    - Title banner containing 'Reference' above actual BOM header.
    - Summary 'TOPLAM' footer row ignored.
    - Prefixed range expansion (ST1L_R1-R3).
    - Strict similarity_percent < 100.0 when ONLY quantity or MPN changes.
    """
    old_csv = tmp_path / "tr_old.csv"
    new_csv = tmp_path / "tr_new.csv"

    old_csv.write_text(
        "FEKA Reference Document Rev.01;;;;;;;\n"
        "Kalem;Ü.A Eleman Num.;Üretici Kodu;Miktar;Miktar Br.;Açıklama;Yerleşim Yeri\n"
        '10;RES_10K;AC0603FR-0710KL;3;AD;"SMD 0603, 10k, %1, 1/10W, Yageo";"ST1L_R1-R3"\n'
        '20;CAP_100N;GCM188R71H104K;2;AD;"SMD 0603, 100nF, 50V, %10, X7R, Murata";"ST1L_C1, ST1L_C2"\n'
        '30;KRMLEHIM;SAC305;0,5;GR;"Krem Lehim, Ag3, Senju";Krem Lehim\n'
        ';;;5;AD;TOPLAM;\n',
        encoding="utf-8-sig"
    )
    new_csv.write_text(
        "FEKA Reference Document Rev.02;;;;;;;\n"
        "Kalem;Ü.A Eleman Num.;Üretici Kodu;Miktar;Miktar Br.;Açıklama;Yerleşim Yeri\n"
        '10;RES_10K;RC0603FR-0710KL;3;AD;"SMD 0603, 10k, %1, 1/10W, Yageo";"ST1L_R1, ST1L_R2, ST1L_R3"\n'
        '20;CAP_100N;GCM188R71H104K;2;AD;"SMD 0603, 100nF, 50V, %10, X7R, Murata";"ST1L_C1, ST1L_C2"\n'
        '30;KRMLEHIM;SAC305;0,5;KG;"Krem Lehim, Ag3, Senju";Krem Lehim\n'
        ';;;5;AD;TOPLAM;\n',
        encoding="utf-8-sig"
    )

    summary = compare_boms(str(old_csv), str(new_csv))
    # 5 SMD RefDes (ST1L_R1, R2, R3, C1, C2) + 1 refless KRMLEHIM = 6; TOPLAM footer skipped!
    assert summary.total_compared == 6
    cats = {d.category for d in summary.differences}
    assert "MPN_DEGISIMI" in cats
    assert "MIKTAR_DEGISIMI" in cats  # Unit changed GR -> KG!
    assert "EKLENEN_REFDES" not in cats
    assert "SILINEN_REFDES" not in cats
    assert summary.similarity_percent < 100.0


def test_codeless_customer_ebom_and_forgotten_qty_update(tmp_path):
    """
    Tests:
    - Customer EBOM without Canias code column (identified by MPN): detects MPN swap on R2.
    - Adding RefDes R3 to a Canias code without bumping Quantity flags MIKTAR_DEGISIMI.
    """
    old_ebom = tmp_path / "ebom_old.csv"
    new_ebom = tmp_path / "ebom_new.csv"

    old_ebom.write_text(
        "MPN,Quantity,Description,Designator\n"
        'AC0603FR-0710KL,2,"RES 10k 0603","R1, R2"\n',
        encoding="utf-8"
    )
    new_ebom.write_text(
        "MPN,Quantity,Description,Designator\n"
        'AC0603FR-0710KL,2,"RES 10k 0603","R1, R3"\n'
        'AC0603FR-0722KL,1,"RES 22k 0603","R2"\n',
        encoding="utf-8"
    )
    s_ebom = compare_boms(str(old_ebom), str(new_ebom))
    cats = {(d.refdes, d.category) for d in s_ebom.differences}
    assert ("R2", "KOD_DEGISIMI") in cats
    assert ("R3", "EKLENEN_REFDES") in cats
    assert s_ebom.similarity_percent < 100.0

    # Forgotten quantity update when adding R3 without bumping qty from 2 to 3
    old_qty = tmp_path / "qty_old.xlsx"
    new_qty = tmp_path / "qty_new.xlsx"
    _write_bom_xlsx(str(old_qty), [
        [10, 2, "RES_10K", "MPN1", 2, "AD", "SMD 0603 10k %1", "", "R1, R2"],
    ])
    _write_bom_xlsx(str(new_qty), [
        [10, 2, "RES_10K", "MPN1", 2, "AD", "SMD 0603 10k %1", "", "R1, R2, R3"],
    ])
    s_qty = compare_boms(str(old_qty), str(new_qty))
    qty_cats = {d.category for d in s_qty.differences}
    assert "EKLENEN_REFDES" in qty_cats
    assert "MIKTAR_DEGISIMI" in qty_cats


def test_cad_bom_part_value_partnumber_vs_canias_bom(tmp_path):
    """
    Tests cross-format comparison:
    - File 1: CAD/Customer BOM with headers 'No,Part,Qty,Value,Part Number,Manufacturer'
      (where 'Part' is RefDes list, 'Value' is Description, 'Part Number' is MPN)
    - File 2: Canias ERP BOM with 'Ü.A Eleman Num.' + 'Üretici Kodu' + 'Açıklama' + 'Yerleşim Yeri'
    """
    cad_csv = tmp_path / "cad_bom.csv"
    canias_csv = tmp_path / "canias_bom.csv"

    cad_csv.write_text(
        "No,Part,Qty,Value,Part Number,Manufacturer\n"
        '1,"ST1L_B1, ST1R_B1",2.0,"SMD SOT23, Voltage Reference, Diodes",ZTL432AQFTA ,Diodes \n'
        '12,"ST1L_D2, \'T1L_D2",2.0,"SMD SMA(DO-214AC), Tvs, SM4TY, Feka(ST/Vishay)",4E42000056(SM4T82CAY) ,Feka \n'
        '23,"ST1L_R1, ST1R_R1",2.0,"SMD 0603 Package, 10k, %1, Yageo",AC0603FR-0710KL ,Yageo \n'
        '42,"T1L_R1, T1R_R1",2.0,"SMD 0603 Package, 10k, %1, Yageo",AC0603FR-0710KL ,Yageo \n'
        '46,Krem Lehim,0.0001,"Krem Lehim, (Ag3), Senju",M705-GRN360-K1-V8 ,Senju \n'
        '47,PCB,1.0,"FEKA Man Upper C FR4",D047-1620-R03(CLS3-8İŞ) ,Odak \n',
        encoding="utf-8"
    )
    canias_csv.write_text(
        "Kalem,Ü. A. Klm. Tipi,Ü.A Eleman Num.,Üretici Kodu,Miktar,Miktar Br.,Açıklama,Alternatif 1,Alternatif 2,Yerleşim Yeri\n"
        '10,2,ICRSSAC00A0L-DI,ZTL432AQFTA,2,AD,"SMD SOT23, Voltage Reference, Diodes",,,"ST1L_B1, ST1R_B1"\n'
        '120,2,DIOSZS6R7AC-ST,SM4T82CAY,2,AD,"SMD DO-214AC, Tvs, SM4T82, ST Microelectronics",DIOST46N8AE-FK,,"ST1L_D2, \'T1L_D2"\n'
        '230,2,RESSS21002FC08AU-YG,AC0603FR-0710KL,2,AD,"SMD 0603 Package, 10k, %1, Yageo",,,"ST1L_R1, ST1R_R1"\n'
        '420,2,RESSS21002FC08AU-YG,AC0603FR-0710KL,4,AD,"SMD 0603 Package, 10k, %1, Yageo",,,"T1L_R1, T1R_R1"\n'
        '460,2,URSAD000057-SN,M705-GRN360-K1-V8,0.0001,GR,"Krem Lehim, (Ag3), Senju",,,Krem Lehim\n'
        '470,2,PCB264711D2EDB3HBKW-OD,D047-1620-R03(CLS3-8İŞ),1,AD,"FEKA Man Upper C FR4",,,PCB\n',
        encoding="utf-8"
    )

    s = compare_boms(str(cad_csv), str(canias_csv))
    # 10 total units (8 SMD RefDes + Krem Lehim + PCB): 8 matched, 2 changed (ST1L_D2, T1L_D2), 1 qty diff (4 -> 6)
    assert s.total_compared == 10
    assert s.unchanged_count == 8
    assert s.added_count == 0
    assert s.removed_count == 0
    assert s.code_changed_count == 2
    assert {(d.refdes, d.category) for d in s.differences if d.category == "KOD_DEGISIMI"} == {
        ("ST1L_D2", "KOD_DEGISIMI"),
        ("T1L_D2", "KOD_DEGISIMI"),
    }
    qty_diffs = [d for d in s.differences if d.category == "MIKTAR_DEGISIMI"]
    assert len(qty_diffs) == 1
    assert qty_diffs[0].old_value == "4"
    assert qty_diffs[0].new_value == "6 AD"



