"""
Bộ kiểm thử tự động cho phiên bản Việt hóa chuẩn Việt Nam (civil-qto-mcp-vn):
- Hệ tọa độ VN-2000 (trục chuẩn CAD và đảo trục trắc địa)
- Đơn vị tính ĐM Thông tư 12/2021/TT-BXD (100m, 100m2, 100m3, md, tấn, cấu kiện, ca máy)
- Đọc & ghi bảng dự toán Việt Nam (G8/Eta/F1 - cấu trúc VL/NC/MTC, PHAT_SINH, PHAT_SINH_TANG_GIAM)
- Trích xuất hố ga & trắc dọc tiếng Việt (CĐN, CĐĐ, HG, BTCT, uPVC D100, Lý trình Km0+000)
- Áo đường chuẩn TCVN (BTNC 12.5, BTNC 19, CPĐD loại I/II, gia cố xi măng, vỉa hè Block/Terrazzo)
- Hố ga đúc sẵn TCVN 10333:2014 & Đào rãnh TCVN 4447:2012
- Kiểm toán thiếu sót công nghệ 6 chuỗi TCVN & Câu hỏi làm rõ HSDT (RFI)
- Đơn giá VNĐ 3 miền, So sánh báo giá NCC (bẫy VAT/vận chuyển), Thanh toán Phụ lục 03a (NĐ 99/2021)
- Bản đồ trực quan HTML/SVG tiếng Việt, So sánh phiên bản, 4 MCP Resources TCVN & 5 Prompts Việt hóa
"""

from __future__ import annotations

import json
from pathlib import Path

import ezdxf
import openpyxl
import pytest

from civil_qto_mcp.boq.boq_writer import apply_boq_modifications_and_pricing
from civil_qto_mcp.boq.completeness_auditor import audit_technological_completeness
from civil_qto_mcp.boq.excel_auditor import inspect_and_audit_boq_xlsx
from civil_qto_mcp.boq.price_and_rfq_engine import (
    match_prices_and_generate_rfq,
    resolve_project_region,
)
from civil_qto_mcp.boq.progress_billing_generator import generate_progress_certificate
from civil_qto_mcp.boq.supplier_bid_tabulator import compare_supplier_quotes_and_build_bid_tab
from civil_qto_mcp.boq.unit_normalizer import normalize_engineering_unit
from civil_qto_mcp.cad.inspector import inspect_civil_dxf
from civil_qto_mcp.cad.manhole_optimizer import optimize_precast_manhole_elements
from civil_qto_mcp.cad.pavement_calculator import calculate_pavement_layer_quantities
from civil_qto_mcp.cad.profile_extractor import extract_longitudinal_profile_data
from civil_qto_mcp.cad.revision_comparator import compare_drawing_and_boq_revisions
from civil_qto_mcp.cad.trench_earthwork_calculator import calculate_trench_earthwork_and_bedding
from civil_qto_mcp.cad.utility_extractor import extract_utility_network_and_levels
from civil_qto_mcp.cad.visual_overlay import export_qto_visual_overlay
from civil_qto_mcp.models.boq_models import (
    BidTabTargetItemInput,
    ProgressItemEntryInput,
    SupplierQuoteInput,
    SupplierQuoteLineInput,
)
from civil_qto_mcp.models.dxf_models import (
    ManholeSpecInput,
    TrenchPipeSegmentInput,
)
from civil_qto_mcp.server import mcp


def test_vn2000_crs_detection_standard_and_swapped_axes(tmp_path: Path) -> None:
    """Kiểm tra nhận diện hệ tọa độ VN-2000 (khu vực Gia Lai / Pleiku) và cảnh báo sai lệch $INSUNITS."""
    # Chuẩn CAD: X = Easting (~500,200 m), Y = Northing (~1,546,000 m) tại Pleiku, Gia Lai
    dxf_std = tmp_path / "pleiku_vn2000_std.dxf"
    doc = ezdxf.new("R2018")
    doc.header["$INSUNITS"] = 4  # Cố tình đặt Millimeters để kiểm tra cảnh báo
    msp = doc.modelspace()
    msp.add_lwpolyline(
        [(500200, 1546000), (500300, 1546000), (500300, 1546050), (500200, 1546050)],
        close=True,
        dxfattribs={"layer": "MAT_DUONG_BTN"},
    )
    msp.add_text("Km0+000", height=1.2, dxfattribs={"layer": "LY_TRINH", "insert": (500210, 1546010)})
    doc.saveas(str(dxf_std))

    rep = inspect_civil_dxf(dxf_std)
    assert rep.crs_and_units.detected_crs_type == "VN_2000"
    assert rep.crs_and_units.inferred_drawing_unit == "m"
    assert rep.crs_and_units.recommended_unit_scale_to_meter == pytest.approx(1.0)
    assert rep.crs_and_units.confidence == "HIGH"
    assert "VN-2000 CHUẨN CAD" in (rep.crs_and_units.eov_axis_convention or "")
    assert any(w.code == "INSUNITS_HEADER_MISMATCH" for w in rep.cad_health_warnings)

    # Đảo trục trắc địa: X = Northing (~2,326,000 m), Y = Easting (~586,000 m) tại Hà Nội
    dxf_swap = tmp_path / "hanoi_vn2000_swapped.dxf"
    doc2 = ezdxf.new("R2018")
    doc2.header["$INSUNITS"] = 6
    msp2 = doc2.modelspace()
    msp2.add_lwpolyline(
        [(2326000, 586000), (2326100, 586000), (2326100, 586080), (2326000, 586080)],
        close=True,
        dxfattribs={"layer": "RANH_DU_AN"},
    )
    doc2.saveas(str(dxf_swap))
    rep2 = inspect_civil_dxf(dxf_swap)
    assert rep2.crs_and_units.detected_crs_type == "VN_2000"
    assert "ĐẢO TRỤC TRẮC ĐỊA" in (rep2.crs_and_units.eov_axis_convention or "")


def test_vn_tt12_unit_normalizer_multipliers() -> None:
    """Kiểm tra chuyển đổi đơn vị tính đặc thù Thông tư 12/2021/TT-BXD."""
    assert normalize_engineering_unit("md") == ("m", 1.0)
    assert normalize_engineering_unit("100m") == ("m", 100.0)
    assert normalize_engineering_unit("100 md") == ("m", 100.0)
    assert normalize_engineering_unit("100m2") == ("m2", 100.0)
    assert normalize_engineering_unit("100 m²") == ("m2", 100.0)
    assert normalize_engineering_unit("100m3") == ("m3", 100.0)
    assert normalize_engineering_unit("10m3") == ("m3", 10.0)
    assert normalize_engineering_unit("tấn") == ("t", 1.0)
    assert normalize_engineering_unit("tạ") == ("t", 0.1)
    assert normalize_engineering_unit("cấu kiện") == ("pcs", 1.0)
    assert normalize_engineering_unit("bộ") == ("pcs", 1.0)
    assert normalize_engineering_unit("hố ga") == ("pcs", 1.0)
    assert normalize_engineering_unit("100 cái") == ("pcs", 100.0)
    assert normalize_engineering_unit("ca máy") == ("shift", 1.0)
    assert normalize_engineering_unit("trọn gói") == ("lump_sum", 1.0)


def test_vn_excel_boq_auditor_and_writer_vl_nc_mtc(tmp_path: Path) -> None:
    """Kiểm tra đọc bảng dự toán 3 thành phần (VL - NC - MTC) và ghi mục phát sinh tiếng Việt."""
    boq_path = tmp_path / "du_toan_g8_vn.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "01_Du_Toan_Duong"
    ws.append(
        [
            "STT",
            "Mã hiệu",
            "Nội dung công việc",
            "ĐVT",
            "Khối lượng",
            "Đơn giá VL",
            "Đơn giá NC",
            "Đơn giá MTC",
            "Thành tiền",
            "Ghi chú",
        ]
    )
    ws.append([1, "AD.23223", "Rải thảm bê tông nhựa chặt BTNC 12.5 dày 5 cm", "100m2", 12.5, 21500000, 1800000, 4200000, "=E2*(F2+G2+H2)", ""])
    ws.append([2, "AD.11211", "Thi công lớp móng cấp phối đá dăm loại I", "100m3", 2.25, 43500000, 4800000, 12500000, "=E3*(F3+G3+H3)", ""])
    ws.append(["", "", "TỔNG CỘNG", "", "", "", "", "", "=SUM(I2:I3)", ""])
    wb.save(str(boq_path))

    audit = inspect_and_audit_boq_xlsx(boq_path)
    assert audit.total_items_extracted == 2
    assert audit.sheet_summaries[0].layout_type == "SPLIT_MATERIAL_LABOR"
    assert audit.items[0].canonical_unit == "m2"
    assert audit.items[0].canonical_quantity == pytest.approx(1250.0)
    assert audit.items[1].canonical_unit == "m3"
    assert audit.items[1].canonical_quantity == pytest.approx(225.0)

    out_path = tmp_path / "du_toan_g8_vn_out.xlsx"
    mod_rep = apply_boq_modifications_and_pricing(
        source_xlsx_path=boq_path,
        output_xlsx_path=out_path,
        round_step=100.0,
        supplemental_items=[
            {
                "sheet_name": "01_Du_Toan_Duong",
                "item_mode": "PHAT_SINH",
                "code": "PS-01",
                "description": "Tưới nhựa dính bám nhũ tương CRS-1 (0,5 kg/m2)",
                "quantity": 1250.0,
                "unit": "m2",
                "material_unit_price": 12000.0,
                "labor_unit_price": 4000.0,
                "equipment_unit_price": 3000.0,
                "justification_note": "Bổ sung theo TCVN 13567-1:2022",
            }
        ],
    )
    assert out_path.exists()
    assert mod_rep.inserted_k_items_count == 1
    assert mod_rep.cached_formula_values_updated is True


def test_vn_utility_extractor_cdn_cdd_and_dn100_pipe(tmp_path: Path) -> None:
    """Kiểm tra trích xuất hố ga tiếng Việt (CĐN/CĐĐ/HG) và đảm bảo ống uPVC D100 không bị hiểu nhầm thành 1000mm."""
    dxf_path = tmp_path / "thoat_nuoc_vn.dxf"
    doc = ezdxf.new("R2018")
    doc.header["$INSUNITS"] = 6
    msp = doc.modelspace()

    msp.add_circle((0.0, 0.0), radius=0.5, dxfattribs={"layer": "HO_GA"})
    msp.add_text("HG-01 | CĐN: 12.50 | CĐĐ: 10.20 | D1000", dxfattribs={"layer": "GHI_CHU_TN", "insert": (0.8, 0.8)})

    msp.add_circle((30.0, 0.0), radius=0.5, dxfattribs={"layer": "HO_GA"})
    msp.add_text("HG-02 | CĐN: 12.40 | CĐĐ: 9.90 | D1000", dxfattribs={"layer": "GHI_CHU_TN", "insert": (30.8, 0.8)})

    msp.add_line((0.0, 0.0), (30.0, 0.0), dxfattribs={"layer": "CONG_THOAT_NUOC"})
    msp.add_text("BTCT D600 i=1.0%", dxfattribs={"layer": "GHI_CHU_TN", "insert": (15.0, 0.6)})

    msp.add_line((0.0, 0.0), (0.0, 10.0), dxfattribs={"layer": "CONG_THOAT_NUOC"})
    msp.add_text("uPVC D100", dxfattribs={"layer": "GHI_CHU_TN", "insert": (0.4, 5.0)})
    doc.saveas(str(dxf_path))

    rep = extract_utility_network_and_levels(
        file_path=dxf_path,
        node_layers=["HO_GA"],
        pipe_layers=["CONG_THOAT_NUOC"],
        text_layers=["GHI_CHU_TN"],
    )
    by_id = {n.node_id: n for n in rep.nodes}
    assert "HG-01" in by_id
    assert by_id["HG-01"].cover_level_m == pytest.approx(12.50)
    assert by_id["HG-01"].invert_level_m == pytest.approx(10.20)
    assert by_id["HG-01"].depth_h1_m == pytest.approx(2.30)

    dns = sorted(p.nominal_diameter_dn_mm for p in rep.pipe_segments if p.nominal_diameter_dn_mm is not None)
    assert 100 in dns  # uPVC D100 phải là 100 mm, không phải 1000 mm!
    assert 600 in dns
    mats = {p.material for p in rep.pipe_segments if p.material}
    assert "BTCT" in mats


def test_vn_longitudinal_profile_dxf_ly_trinh_cao_do(tmp_path: Path) -> None:
    """Kiểm tra đọc bảng trắc dọc tiếng Việt (Lý trình Km0+..., Cao độ tự nhiên, Cao độ đáy cống, Giao cắt)."""
    prof_dxf = tmp_path / "trac_doc_vn.dxf"
    doc = ezdxf.new("R2018")
    msp = doc.modelspace()
    msp.add_text("Cao độ tự nhiên (m)", dxfattribs={"insert": (0, 30)})
    msp.add_text("Cao độ đáy cống (m)", dxfattribs={"insert": (0, 20)})
    msp.add_text("Lý trình", dxfattribs={"insert": (0, 10)})

    msp.add_text("15.20", dxfattribs={"insert": (20, 30)})
    msp.add_text("14.30", dxfattribs={"insert": (20, 20)})
    msp.add_text("Km0+000.00", dxfattribs={"insert": (20, 10)})

    msp.add_text("15.50", dxfattribs={"insert": (50, 30)})
    msp.add_text("13.70", dxfattribs={"insert": (50, 20)})
    msp.add_text("Km0+040.00", dxfattribs={"insert": (50, 10)})

    msp.add_text("Giao cắt cáp ngầm 22kV", dxfattribs={"insert": (35, 42)})
    doc.saveas(str(prof_dxf))

    rep = extract_longitudinal_profile_data(
        profile_name="Tuyến thoát nước mưa T1",
        nominal_diameter_dn_mm=400,
        dxf_path=prof_dxf,
    )
    assert len(rep.stations) == 2
    assert rep.total_profile_length_m == pytest.approx(40.0)
    assert rep.crossings_count == 1
    assert rep.hand_excavation_m3 > 0.0


def test_vn_pavement_presets_tcvn_btnc_cpdd_and_sidewalk() -> None:
    """Kiểm tra 3 bộ kết cấu áo đường chuẩn TCVN Việt Nam."""
    rep_urban = calculate_pavement_layer_quantities(
        net_surface_area_m2=2000.0,
        active_edge_perimeter_m=300.0,
        preset_name="VN_URBAN_ASPHALT_ROAD",
    )
    assert rep_urban.preset_used == "VN_URBAN_ASPHALT_ROAD"
    assert rep_urban.total_structure_thickness_cm == pytest.approx(55.0)
    assert len(rep_urban.layers) == 5
    assert "BTNC 12.5" in rep_urban.layers[0].layer_name
    assert "CPĐD" in rep_urban.layers[2].layer_name or "Cấp phối đá dăm loại I" in rep_urban.layers[2].layer_name

    rep_ctb = calculate_pavement_layer_quantities(
        net_surface_area_m2=1000.0,
        preset_name="VN_HEAVY_ROAD_CTB",
    )
    assert rep_ctb.total_structure_thickness_cm == pytest.approx(57.0)

    rep_sw = calculate_pavement_layer_quantities(
        net_surface_area_m2=500.0,
        preset_name="VN_SIDEWALK_TERRAZZO_BLOCK",
    )
    assert rep_sw.total_structure_thickness_cm == pytest.approx(35.0)


def test_vn_manhole_optimizer_tcvn10333_and_trench_tcvn4447() -> None:
    """Kiểm tra tổ hợp hố ga BTCT đúc sẵn TCVN 10333:2014 và đào rãnh ống TCVN 4447:2012."""
    mh_rep = optimize_precast_manhole_elements(
        manholes=[
            ManholeSpecInput(node_id="HG-01", total_depth_h1_m=2.60, nominal_diameter_mm=1000, surface_type="ASPHALT_OR_ROAD"),
            ManholeSpecInput(node_id="HG-02", total_depth_h1_m=3.10, nominal_diameter_mm=1500, surface_type="PAVING_BLOCK"),
            ManholeSpecInput(node_id="HG-NONG", total_depth_h1_m=1.30, nominal_diameter_mm=1000, surface_type="GREEN_OR_UNPAVED"),
            ManholeSpecInput(node_id="HT-01", total_depth_h1_m=1.92, nominal_diameter_mm=500, node_type="GULLY_50X50"),
        ],
        catalog_profile="VN_TCVN_10333_PRECAST",
    )
    assert mh_rep.manholes_count == 3
    assert mh_rep.gullies_count == 1
    assert mh_rep.shallow_flat_slab_count == 1
    bom_codes = {b.element_code for b in mh_rep.consolidated_bom}
    assert "HG-DAY-D1000 TCVN10333" in bom_codes
    assert "HG-DAY-D1500 TCVN10333" in bom_codes
    assert "HG-DAN-D1000/700 TCVN10333" in bom_codes
    assert "NAP-GANG-D400-850x850" in bom_codes
    assert "NAP-GANG-C250-D700" in bom_codes
    assert "HT-DAY-500x500x80" in bom_codes
    assert "SCR-GANG-500x500-D400" in bom_codes

    tr_rep = calculate_trench_earthwork_and_bedding(
        pipe_segments=[
            TrenchPipeSegmentInput(
                segment_id="T1-BTCT",
                utility_type="STORM_DRAIN",
                pipe_material="BTCT",
                nominal_diameter_dn_mm=600,
                length_m=40.0,
                start_depth_to_invert_m=2.10,
                end_depth_to_invert_m=2.30,
            ),
            TrenchPipeSegmentInput(
                segment_id="CN-HDPE",
                utility_type="WATER_PRESSURE",
                pipe_material="HDPE",
                nominal_diameter_dn_mm=110,
                length_m=50.0,
                start_depth_to_invert_m=1.10,
                end_depth_to_invert_m=1.10,
            ),
        ],
        standard_profile="VN_TCVN_4447_TT12",
    )
    assert tr_rep.standard_profile == "VN_TCVN_4447_TT12"
    assert tr_rep.pipe_breakdowns[0].outer_diameter_m == pytest.approx(0.744, abs=0.005)  # 0.6 * 1.24
    assert tr_rep.pipe_breakdowns[1].outer_diameter_m == pytest.approx(0.110, abs=0.002)  # 0.11 * 1.00


def test_vn_completeness_auditor_6_chains_and_rfi(tmp_path: Path) -> None:
    """Kiểm tra phát hiện thiếu sót công nghệ 6 chuỗi TCVN và sinh câu hỏi làm rõ HSDT (RFI) tiếng Việt."""
    boq_path = tmp_path / "hsdt_thieu_cong_nghe.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    assert ws1 is not None
    ws1.title = "01_Giao_Thong"
    ws1.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws1.append([1, "AD.1", "Rải thảm bê tông nhựa chặt BTNC 12.5 dày 5cm", "m2", 1200.0, 280000, "=E2*F2"])
    ws1.append([2, "AD.2", "Rải thảm bê tông nhựa chặt BTNC 19 dày 7cm", "m2", 1200.0, 350000, "=E3*F3"])
    ws1.append([3, "AL.1", "Lát vỉa hè gạch Terrazzo M300", "m2", 400.0, 290000, "=E4*F4"])
    ws1.append([4, "AF.1", "Đổ bê tông nền nhà xưởng M300 dày 20cm", "m2", 600.0, 480000, "=E5*F5"])

    ws2 = wb.create_sheet("02_Thoat_Nuoc_Cap_Nuoc")
    ws2.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws2.append([1, "BB.1", "Lắp đặt cống BTCT D600 thoát nước mưa", "md", 120.0, 1900000, "=E2*F2"])
    ws2.append([2, "BB.2", "Lắp đặt hố ga BTCT D1000", "cái", 10.0, 12000000, "=E3*F3"])
    ws2.append([3, "BB.3", "Lắp đặt nắp hố ga gang cầu D400", "bộ", 7.0, 2800000, "=E4*F4"])
    ws2.append([4, "BB.4", "Lắp đặt ống HDPE PN16 D110 cấp nước PCCC", "md", 180.0, 390000, "=E5*F5"])

    ws3 = wb.create_sheet("03_Mong")
    ws3.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws3.append([1, "AF.2", "Bê tông móng băng M250 đá 1x2", "m3", 85.0, 1950000, "=E2*F2"])
    wb.save(str(boq_path))

    rep = audit_technological_completeness(
        boq_xlsx_path=boq_path,
        cad_shallow_pipe_concrete_m3=9.5,
        project_profile="VN_TCVN_TT12",
        locale="vi",
    )
    rule_ids = {f.rule_id for f in rep.findings}
    assert {
        "ASPH-01-TACK-COAT",
        "ASPH-02-TIE-IN-JOINT",
        "PAV-01-MISSING-CURB",
        "SEW-01-MISSING-MANHOLE-COVERS",
        "SEW-02-SHALLOW-CONCRETE-ENCASEMENT",
        "WAT-01-PRESSURE-TEST",
        "FND-01-BLINDING-CONCRETE",
        "SLB-01-CONTRACTION-JOINTS",
    }.issubset(rule_ids)
    cov_f = next(f for f in rep.findings if f.rule_id == "SEW-01-MISSING-MANHOLE-COVERS")
    assert cov_f.recommended_quantity == pytest.approx(3.0)
    assert cov_f.ready_supplemental_item.item_mode == "PHAT_SINH"
    assert any("Đề nghị Bên mời thầu" in q for q in rep.technical_clarification_questions)


def test_vn_price_matcher_regions_vnd_and_supplier_bid_tab_vat_trap(tmp_path: Path) -> None:
    """Kiểm tra định tuyến 3 miền VN, áp giá VNĐ, và so sánh báo giá NCC bắt bẫy chưa gồm VAT."""
    assert resolve_project_region("Gia Lai") == "Miền Trung & Tây Nguyên (Đà Nẵng / Gia Lai)"
    assert resolve_project_region("Hà Nội") == "Miền Bắc (Hà Nội & ĐBSH)"
    assert resolve_project_region("TP.HCM") == "Miền Nam (TP.HCM & Đông Nam Bộ)"

    boq_path = tmp_path / "boq_gialai.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Du_Toan"
    ws.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws.append([1, "1", "Rải thảm BTNC 12.5 dày 5cm", "m2", 500.0, 0, 0])
    ws.append([2, "2", "Cấp phối đá dăm loại I Dmax 25", "m3", 120.0, 0, 0])
    ws.append([3, "3", "Lắp đặt bó vỉa bê tông M300", "md", 200.0, 0, 0])
    wb.save(str(boq_path))

    pr_rep = match_prices_and_generate_rfq(
        boq_xlsx_path=boq_path,
        project_location="Pleiku, Gia Lai",
        database_dir=tmp_path,
    )
    assert pr_rep.resolved_region == "Miền Trung & Tây Nguyên (Đà Nẵng / Gia Lai)"
    assert pr_rep.matched_rows_count == 3
    assert pr_rep.estimated_grand_total_net > 200_000_000.0  # Đơn giá VNĐ!

    bid_xlsx = tmp_path / "Bang_So_Sanh_Bao_Gia.xlsx"
    bid_rep = compare_supplier_quotes_and_build_bid_tab(
        target_items=[
            BidTabTargetItemInput(item_id="VT-01", description="Gạch Block tự chèn dày 8cm", unit="m2", required_quantity=400.0),
            BidTabTargetItemInput(item_id="VT-02", description="Bó vỉa bê tông 23x26x100cm", unit="md", required_quantity=200.0),
        ],
        supplier_quotes=[
            SupplierQuoteInput(
                supplier_name="NCC Vật liệu Miền Trung A",
                lines=[
                    SupplierQuoteLineInput(item_id="VT-01", quoted_unit_price=165000.0),
                    SupplierQuoteLineInput(item_id="VT-02", quoted_unit_price=195000.0),
                ],
                freight_mode="PER_TRUCKLOAD",
                freight_rate=5500000.0,
                unloading_fee_per_pallet=150000.0,
                payment_terms="Thanh toán 100% trước khi giao hàng",
                notes_and_conditions="Đơn giá tại kho chưa bao gồm thuế VAT 8%, chưa gồm cẩu hạ hàng, cọc pallet không hoàn lại.",
            ),
            SupplierQuoteInput(
                supplier_name="NCC Bê tông Đúc sẵn B",
                lines=[
                    SupplierQuoteLineInput(item_id="VT-01", quoted_unit_price=195000.0),
                    SupplierQuoteLineInput(item_id="VT-02", quoted_unit_price=220000.0),
                ],
                freight_mode="INCLUDED",
                payment_terms="Thanh toán sau 30 ngày nghiệm thu",
            ),
        ],
        currency="VND",
        locale="vi",
        output_xlsx_path=bid_xlsx,
    )
    assert bid_xlsx.exists()
    assert bid_rep.currency == "VND"
    sup_a = next(s for s in bid_rep.supplier_summaries if s.supplier_name == "NCC Vật liệu Miền Trung A")
    assert any("VAT_EXCLUDED" in w for w in sup_a.fine_print_warnings)
    assert any("UNLOADING_EXCLUDED" in w for w in sup_a.fine_print_warnings)
    assert any("ADVANCE_PAYMENT_REQUIRED" in w for w in sup_a.fine_print_warnings)
    wb_bid = openpyxl.load_workbook(bid_xlsx)
    assert wb_bid.sheetnames == ["So_Sanh_Bao_Gia"]
    wb_bid.close()


def test_vn_progress_certificate_pl03a_nd99_and_signatures(tmp_path: Path) -> None:
    """Kiểm tra lập Hồ sơ thanh toán Phụ lục 03a (NĐ 99/2021) với VAT 8%, bảo hành 5% và chữ ký 3 bên."""
    out_pl03a = tmp_path / "Phu_Luc_03a_Dot1.xlsx"
    rep = generate_progress_certificate(
        progress_entries=[
            ProgressItemEntryInput(
                item_key="AD.1",
                description="Rải thảm bê tông nhựa chặt BTNC 12.5 dày 5cm",
                unit="m2",
                contracted_quantity=1000.0,
                contracted_unit_price=280000.0,
                previous_cumulative_quantity=300.0,
                current_period_quantity=500.0,
                measurement_proof_formula="Đo bóc thực tế đoạn Km0+000 - Km0+100: 100m x 5m = 500 m2",
            ),
            ProgressItemEntryInput(
                item_key="AL.1",
                description="Lắp đặt bó vỉa bê tông đúc sẵn 23x26x100cm",
                unit="md",
                contracted_quantity=200.0,
                contracted_unit_price=310000.0,
                previous_cumulative_quantity=100.0,
                current_period_quantity=120.0,  # Vượt 20 md -> cảnh báo phát sinh!
            ),
        ],
        project_name="Nâng cấp Đường nội thị TP. Pleiku",
        certificate_number="Đợt 2 (Phụ lục 03a)",
        billing_period="Tháng 12/2026",
        client_name="Ban QLDA ĐTXD tỉnh Gia Lai",
        contractor_name="Công ty CP Xây dựng Giao thông",
        consultant_name="Công ty TVGS Hạ tầng Tây Nguyên",
        advance_deduction_percent=10.0,
        retention_percent=5.0,
        vat_percent=8.0,
        currency="VND",
        locale="vi",
        output_xlsx_path=out_pl03a,
    )
    assert out_pl03a.exists()
    assert rep.currency == "VND"
    assert rep.overrun_items_count == 1
    assert rep.vat_percent == pytest.approx(8.0)
    # Kỳ này = 500*280k + 120*310k = 140,000,000 + 37,200,000 = 177,200,000
    assert rep.current_period_gross_work_amount == pytest.approx(177_200_000.0)
    assert rep.net_invoicable_amount == pytest.approx(177_200_000.0 * 0.85)
    assert rep.vat_amount == pytest.approx(177_200_000.0 * 0.85 * 0.08)

    wb = openpyxl.load_workbook(out_pl03a)
    assert wb.sheetnames == ["1_PL03a_Thanh_Toan", "2_Dien_Giai_Khoi_Luong"]
    ws1 = wb["1_PL03a_Thanh_Toan"]
    all_texts = [str(cell.value or "") for row in ws1.iter_rows() for cell in row]
    assert any("PHỤ LỤC 03a" in t for t in all_texts)
    assert any("ĐẠI DIỆN TƯ VẤN GIÁM SÁT" in t for t in all_texts)
    wb.close()


def test_vn_visual_overlay_and_revision_comparator_and_mcp_resources(tmp_path: Path) -> None:
    """Kiểm tra bản đồ kiểm tra HTML/SVG tiếng Việt, so sánh phiên bản và 4 MCP Resources TCVN."""
    dxf_r0 = tmp_path / "thiet_ke_r0.dxf"
    doc0 = ezdxf.new("R2018")
    doc0.modelspace().add_lwpolyline([(0, 0), (10, 0), (10, 10), (0, 10)], close=True, dxfattribs={"layer": "MAT_DUONG"})
    doc0.saveas(str(dxf_r0))

    vis = export_qto_visual_overlay(
        file_path=dxf_r0,
        boundary_layers=["MAT_DUONG"],
        output_dir=tmp_path / "overlay_vi",
        locale="vi",
    )
    html_vi = Path(vis.output_html_path).read_text(encoding="utf-8")
    assert "Bản đồ Trực quan Kiểm tra Bóc tách Khối lượng (QTO)" in html_vi
    assert "Diện tích ròng" in html_vi

    # Kiểm tra so sánh phiên bản BoQ sinh PHAT_SINH & PHAT_SINH_TANG_GIAM
    boq0 = tmp_path / "boq_r0.xlsx"
    wb0 = openpyxl.Workbook()
    ws0 = wb0.active
    assert ws0 is not None
    ws0.title = "Duong"
    ws0.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws0.append(["1", "M1", "Bó vỉa bê tông M300", "md", 100.0, 300000.0, 30000000.0])
    wb0.save(str(boq0))

    boq1 = tmp_path / "boq_r1.xlsx"
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    assert ws1 is not None
    ws1.title = "Duong"
    ws1.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws1.append(["1", "M1", "Bó vỉa bê tông M300", "md", 130.0, 300000.0, 39000000.0])
    ws1.append(["2", "M2", "Tưới nhựa dính bám", "m2", 500.0, 18000.0, 9000000.0])
    wb1.save(str(boq1))

    rev = compare_drawing_and_boq_revisions(
        old_boq_xlsx_path=boq0,
        new_boq_xlsx_path=boq1,
        locale="vi",
    )
    modes = {v.item_mode for v in rev.ready_variation_items}
    assert modes == {"PHAT_SINH", "PHAT_SINH_TANG_GIAM"}

    # Kiểm tra 4 MCP Resources TCVN & 5 Prompts Việt hóa
    res_mgr = mcp._resource_manager._resources
    for uri in (
        "civil-qto://standards/vn-tcvn-earthwork-trench",
        "civil-qto://standards/vn-pavement-tcvn",
        "civil-qto://standards/vn-precast-manhole-tcvn10333",
        "civil-qto://standards/vn-completeness-and-boq-rules",
    ):
        assert uri in res_mgr
        payload = json.loads(res_mgr[uri].fn())
        assert isinstance(payload, dict)

    prompt_mgr = mcp._prompt_manager._prompts
    p_text = prompt_mgr["tender_full_audit"].fn(cad_file_path="a.dxf", boq_xlsx_path="b.xlsx")
    assert "VN-2000" in p_text
    assert "VN_TCVN_TT12" in p_text


def test_vn_progress_certificate_from_contract_boq_and_cross_section_from_dxf(tmp_path: Path) -> None:
    """Kiểm tra trực tiếp 2 đường chạy từ file thực tế: PL03a từ Excel HĐ và Trắc ngang từ DXF tim tuyến."""
    from civil_qto_mcp.cad.cross_section_calculator import (
        calculate_cross_section_and_embankment_qto,
    )

    contract_xlsx = tmp_path / "hop_dong_boq_vn.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Hop_Dong"
    ws.append(["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"])
    ws.append([1, "AD.1", "Rải thảm BTNC 12.5", "m2", 1000.0, 280000.0, "=E2*F2"])
    ws.append([2, "AL.1", "Bó vỉa bê tông M300", "md", 200.0, 300000.0, "=E3*F3"])
    wb.save(str(contract_xlsx))

    out_pl = tmp_path / "PL03a_tu_HD.xlsx"
    cert = generate_progress_certificate(
        contract_boq_xlsx_path=contract_xlsx,
        default_completion_percent=50.0,
        output_xlsx_path=out_pl,
    )
    assert out_pl.exists()
    assert cert.items_processed_count == 2
    assert cert.current_period_gross_work_amount == pytest.approx(170_000_000.0)

    align_dxf = tmp_path / "tim_tuyen_vn.dxf"
    doc = ezdxf.new("R2018")
    doc.header["$INSUNITS"] = 6
    doc.modelspace().add_line((0, 0), (150, 0), dxfattribs={"layer": "TIM_TUYEN"})
    doc.saveas(str(align_dxf))

    cs_rep = calculate_cross_section_and_embankment_qto(
        dxf_path=align_dxf,
        alignment_layers=["TIM_TUYEN"],
    )
    assert cs_rep.total_alignment_length_m == pytest.approx(150.0)


def test_vn_installer_patch_backup_self_test_and_uninstall(tmp_path: Path) -> None:
    """Kiểm tra trình cài đặt nhanh 1-click: self-test, ghi JSON + backup .bak và gỡ cài đặt."""
    from civil_qto_mcp.installer import (
        SERVER_KEY,
        install_to_system,
        run_self_test,
        uninstall_from_system,
    )

    ok, msg = run_self_test()
    assert ok is True
    assert "21 công cụ MCP" in msg
    assert "9 tài nguyên TCVN" in msg

    fake_cfg = tmp_path / "mcp_config.json"
    fake_cfg.write_text('{"mcpServers": {"other": {"command": "echo"}}}', encoding="utf-8")

    rc = install_to_system(
        install_dir=tmp_path / "app",
        config_paths_override=[("TestApp", fake_cfg)],
        interactive=False,
    )
    assert rc == 0
    patched = json.loads(fake_cfg.read_text(encoding="utf-8"))
    assert "other" in patched["mcpServers"]
    assert SERVER_KEY in patched["mcpServers"]
    assert "--stdio" in patched["mcpServers"][SERVER_KEY]["args"]
    # Kiểm tra file sao lưu .bak đã được tạo
    backups = list(tmp_path.glob("mcp_config.json.*.bak"))
    assert len(backups) == 1

    rc_un = uninstall_from_system(
        install_dir=tmp_path / "app",
        config_paths_override=[("TestApp", fake_cfg)],
    )
    assert rc_un == 0
    cleaned = json.loads(fake_cfg.read_text(encoding="utf-8"))
    assert SERVER_KEY not in cleaned["mcpServers"]
    assert "other" in cleaned["mcpServers"]


