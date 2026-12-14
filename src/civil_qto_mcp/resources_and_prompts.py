"""
MCP Resources & One-Click Engineering Workflow Prompts for civil-qto-mcp (v0.7.0).

Exposes:
- 5 deterministic Engineering Reference MCP Resources (`civil-qto://standards/...` & `civil-qto://workflow/...`)
- 5 One-Click Engineering Workflow MCP Prompts (`tender_full_audit`, `roadworks_and_paving_qto`,
  `utility_network_and_trench_qto`, `supplier_bid_tabulation`, `monthly_progress_billing`)
"""

from __future__ import annotations

import json
from typing import Any


def register_resources_and_prompts(mcp: Any) -> None:
    """Register all 5 engineering reference resources and 5 workflow prompts on the MCPServer instance."""

    # =========================================================================
    # MCP RESOURCES (5 Engineering Reference Standards & Protocols)
    # =========================================================================

    @mcp.resource("civil-qto://standards/en1610-trench-widths")
    def get_en1610_trench_widths_resource() -> str:
        """MSZ EN 1610 / DIN 4124 utility trench bottom widths, pipe OD multipliers, bedding, and shoring thresholds."""
        data = {
            "standard": "MSZ EN 1610 / DIN 4124",
            "minimum_width_by_dn_mm": [
                {"dn_range": "<= 225", "formula": "OD + 0.40 m"},
                {"dn_range": "226 - 350", "formula": "OD + 0.50 m"},
                {"dn_range": "351 - 700", "formula": "OD + 0.70 m"},
                {"dn_range": "701 - 1200", "formula": "OD + 0.85 m"},
                {"dn_range": "> 1200", "formula": "OD + 1.00 m"},
            ],
            "minimum_width_by_depth_m": [
                {"depth_range": "< 1.00 m", "min_bottom_width_m": 0.60},
                {"depth_range": "1.00 - 1.75 m", "min_bottom_width_m": 0.80},
                {"depth_range": "1.76 - 4.00 m", "min_bottom_width_m": 0.90},
                {"depth_range": "> 4.00 m", "min_bottom_width_m": 1.00},
            ],
            "pipe_od_multipliers": {
                "KG-PVC / PVC-U": 1.04,
                "PP Pragma / Corrugated": 1.14,
                "KPE / PE100 / HDPE": 1.00,
                "Reinforced Concrete (VB)": 1.24,
                "Ductile Iron / Steel": 1.08,
            },
            "bedding_and_protection_defaults": {
                "lower_bedding_thickness_m": 0.10,
                "protective_cover_above_crown_m": 0.30,
                "shoring_depth_threshold_m": 1.25,
                "shallow_cover_concrete_protection_threshold_m": 1.00,
                "depth_bands_terc_vob": ["0.00 - 1.50 m", "1.50 - 3.00 m", "> 3.00 m"],
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/pavement-densities-and-factors")
    def get_pavement_densities_resource() -> str:
        """EN 13108 / EN 13285 / EN 14227 pavement layer bulk densities, compaction multipliers, and pallet logistics norms."""
        data = {
            "standards": ["EN 13108 (Asphalt)", "EN 13285 (Unbound Granular)", "EN 14227 (CBM/CKT)", "EN 1338 (Paving Blocks)"],
            "layers": [
                {"material": "AC 11 / AC 16 / AC 22 / SMA Asphalt", "bulk_density_t_per_m3": 2.40, "compaction_factor": 1.00, "waste_factor": 1.02},
                {"material": "CKT-4 / CBM Cement-Bound Base", "bulk_density_t_per_m3": 2.25, "compaction_factor": 1.20, "waste_factor": 1.03},
                {"material": "FZKA 0/63 / M22 Crushed Stone Sub-base", "bulk_density_t_per_m3": 2.05, "compaction_factor": 1.15, "waste_factor": 1.03},
                {"material": "2/5 mm Crushed Stone Bedding (Ágyazó zúzalék)", "bulk_density_t_per_m3": 1.65, "compaction_factor": 1.15, "waste_factor": 1.05},
                {"material": "0/4 mm Sand / Bedding Gravel", "bulk_density_t_per_m3": 1.75, "compaction_factor": 1.15, "waste_factor": 1.05},
                {"material": "Separation Geotextile (GRK 200-300 g/m2)", "bulk_density_t_per_m3": None, "compaction_factor": 1.00, "waste_factor": 1.12},
            ],
            "pallet_and_truckload_logistics_defaults": {
                "standard_truck_payload_tonnes": 24.0,
                "paving_block_8cm": {"weight_kg_per_m2": 180.0, "m2_per_pallet": 9.6, "cutting_waste_factor": 1.03},
                "paving_block_6cm": {"weight_kg_per_m2": 135.0, "m2_per_pallet": 10.8, "cutting_waste_factor": 1.03},
                "paving_block_10cm": {"weight_kg_per_m2": 225.0, "m2_per_pallet": 8.0, "cutting_waste_factor": 1.03},
                "road_curb_15x30x100": {"weight_kg_per_m": 110.0, "m_per_pallet": 12.0},
                "garden_curb_5x20x100": {"weight_kg_per_m": 23.0, "m_per_pallet": 42.0},
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/precast-manhole-catalogs")
    def get_precast_manhole_catalogs_resource() -> str:
        """DIN EN 1917, ASTM C478, and SzeBeton T2 precast manhole & road gully modular heights."""
        data = {
            "catalogs_supported": ["DIN_EN_1917_STD", "ASTM_C478_US", "SZEBETON_T2_HU"],
            "szebeton_t2_hu_rules": {
                "cover_deduction_h1_to_h2_cm": 17.0,
                "dn1000_base_afe_cm": 65.0,
                "dn1200_base_afe_cm": 75.0,
                "cone_asz_cm": 60.0,
                "shallow_flat_slab_aft_cm": 20.0,
                "shaft_rings_agy_cm": [100, 75, 50, 25],
                "adjustment_rings_szb_cm": [10, 8, 6],
                "spare_adjustment_ring_rule": "+1 pcs SZB 60/10 per manhole",
                "gully_50x50_standard": "VA-F 80 cm + VA-GY 50 cm + VA-GY 100 cm + DUNA 500x500 D400 grate",
                "paving_block_cover_rule": "600x600 mm square-frame circular D400 cover (HYDROTEC)",
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/technological-completeness-chains")
    def get_completeness_chains_resource() -> str:
        """6 Civil Engineering Technological Completeness Chains + Lidl BBS Specification Checklist."""
        data = {
            "chains": {
                "ASPHALT_CHAIN": ["Bituminous tack coat (C40B)", "Existing asphalt full-depth saw-cutting & hot joint sealing", "Perimeter curbs", "Manhole cover leveling"],
                "PAVING_BLOCK_CHAIN": ["2/5 mm bedding layer", "Perimeter curbs + C20/25 concrete bed & haunching", "Separation geotextile", "3% cutting waste"],
                "GRAVITY_SEWER_CHAIN": ["Manhole vs. D400 cover count parity", "EN 1610 trench width & bedding", "Hand excavation at crossings", "Shallow (<1.0m) C12/15 concrete encasement", "Watertightness & CCTV test"],
                "PRESSURE_WATER_CHAIN": ["Concrete thrust blocks at bends/tees", "Hydrostatic pressure test, disinfection & accredited water sampling", "Warning tape"],
                "RC_FOUNDATION_CHAIN": ["10 cm C12/15 blinding concrete (+10 cm lateral overhang)", "Formwork", "Rebar", "Plinth XPS perimeter insulation"],
                "INDUSTRIAL_SLAB_CHAIN": ["Double PE sliding membrane", "Steel fiber / mesh + surface hardener", "Curing compound", "6x6 m saw-cut contraction joints & PU sealant"],
            },
            "lidl_bbs_profile_rules": [
                "Replace grass grid (gyeprács) in parking bays with 20x20x8 cm anthracite chamferless paving blocks + white parking marker blocks.",
                "Install Lidl-standard stainless steel L-angle separator profile at block paving / asphalt transitions.",
                "Use 600x600 mm square-frame circular D400 covers in block paving zones.",
            ],
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://workflow/hitl-3-step-protocol")
    def get_hitl_protocol_resource() -> str:
        """3-Step Human-in-the-Loop (HITL) Civil Engineering QTO & BoQ Auditing Protocol."""
        return (
            "# 3-Step Human-in-the-Loop (HITL) Civil QTO & BoQ Protocol\n\n"
            "1. **Step 1 – Discovery & Conversion:** Convert `.dwg` (`convert_dwg_to_dxf`) or vector `.pdf` "
            "(`convert_vector_pdf_to_dxf`), then run `inspect_civil_dxf` to verify CRS/units (`EOV`/`UTM`/meters) "
            "and layer names before measuring.\n"
            "2. **Step 2 – Deterministic CAD Take-Off:** Run `measure_linear_and_area_features`, "
            "`extract_utility_network_and_levels`, `calculate_tin_earthwork_volumes`, "
            "`calculate_trench_earthwork_and_bedding`, `calculate_pavement_layer_quantities`, "
            "`calculate_cross_section_and_embankment_qto`, `optimize_precast_manhole_elements`, "
            "and `export_qto_visual_overlay`.\n"
            "3. **Step 3 – BoQ Audit, Pricing & Billing:** Run `inspect_and_audit_boq_xlsx` (excluding hidden sheets/rows), "
            "`compare_qto_with_boq`, `audit_technological_completeness`, `compare_supplier_quotes_and_build_bid_tab`, "
            "`apply_boq_modifications_and_pricing`, and `generate_progress_certificate`.\n\n"
            "## 5 Mandatory Executive Tender Summary Quantities\n"
            "1. Paving surfaces (`m2` internal vs. public road)\n"
            "2. Manholes & road gullies (`pcs` by DN)\n"
            "3. Major structures (oil separators, detention tanks, retaining walls)\n"
            "4. Utility pipe lengths (`m` by DN & material)\n"
            "5. Earthwork volumes (`m3` topsoil, cut, fill, spoil haul-off)\n"
        )

    # =========================================================================
    # VIETNAM STANDARDS MCP RESOURCES (4 Chuẩn Kỹ thuật & Định mức Việt Nam)
    # =========================================================================

    @mcp.resource("civil-qto://standards/vn-tcvn-earthwork-trench")
    def get_vn_tcvn_earthwork_trench_resource() -> str:
        """Tiêu chuẩn đào đắp đất & rãnh thoát nước Việt Nam (TCVN 4447:2012, TCVN 7957:2023, ĐM TT12/2021/TT-BXD)."""
        data = {
            "tieu_chuan_ap_dung": [
                "TCVN 4447:2012 – Công tác đất – Thi công và nghiệm thu",
                "TCVN 7957:2023 – Thoát nước – Mạng lưới và công trình bên ngoài – Yêu cầu thiết kế",
                "Thông tư 12/2021/TT-BXD – Định mức dự toán xây dựng công trình (Chương AB)",
            ],
            "he_toa_do_quoc_gia": "VN-2000 (múi chiếu 3° k0=0.9999 hoặc 6° k0=0.9996; lưu ý X trắc địa = Bắc, Y trắc địa = Đông)",
            "phan_cap_chieu_sau_dao_TT12": ["<= 1.0 m", "<= 2.0 m", "<= 3.0 m", "> 3.0 m"],
            "nguong_chong_vach_ho_dao_m": {
                "dat_yeu_cat_pha": 1.00,
                "dat_set_pha_cat_chat": 1.25,
                "dat_set_cung": 1.50,
            },
            "he_so_duong_kinh_ngoai_ong": {
                "uPVC / PVC-U": 1.04,
                "HDPE / PPR (tính theo đường kính ngoài De)": 1.00,
                "HDPE gân xoắn 2 lớp": 1.14,
                "Cống tròn BTCT ly tâm / rung ép": 1.24,
                "Ống gang cầu / thép": 1.08,
            },
            "he_so_toi_xop_van_chuyen_dat_thua": {"dat_cap_I_II": 1.20, "dat_cap_III_IV": 1.25},
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/vn-pavement-tcvn")
    def get_vn_pavement_tcvn_resource() -> str:
        """Tiêu chuẩn kết cấu áo đường & vỉa hè Việt Nam (TCVN 13567-1:2022, TCVN 8859:2023, TCVN 8858:2023)."""
        data = {
            "tieu_chuan_ap_dung": [
                "TCVN 13567-1:2022 – Lớp mặt đường bằng hỗn hợp nhựa nóng (BTNC 12.5, BTNC 19, BTNC 25)",
                "TCVN 8859:2023 – Lớp móng cấp phối đá dăm (CPĐD loại I Dmax25, CPĐD loại II Dmax37.5)",
                "TCVN 8858:2023 – Móng cấp phối đá dăm và cấp phối thiên nhiên gia cố xi măng",
                "TCVN 6476:1999 – Gạch bê tông tự chèn lát vỉa hè",
            ],
            "thong_so_vat_lieu_chuan_vn": [
                {"vat_lieu": "BTNC 12.5 / BTNC 19", "ty_trong_tan_m3": 2.40, "he_so_lu_len": 1.00, "hao_hut": 1.02},
                {"vat_lieu": "CPĐD loại I (Dmax 25)", "ty_trong_tan_m3": 2.15, "he_so_lu_len": 1.32, "hao_hut": 1.02},
                {"vat_lieu": "CPĐD loại II (Dmax 37.5)", "ty_trong_tan_m3": 2.10, "he_so_lu_len": 1.35, "hao_hut": 1.02},
                {"vat_lieu": "CPĐD gia cố xi măng 5%", "ty_trong_tan_m3": 2.25, "he_so_lu_len": 1.28, "hao_hut": 1.02},
                {"vat_lieu": "Vải địa kỹ thuật ART12/ART15", "ty_trong_tan_m3": None, "he_so_lu_len": 1.00, "hao_hut_chong_mi": 1.12},
            ],
            "tuoi_nhua_chuan": {
                "tham_bam_tren_CPDD": "Nhựa lỏng MC70 hoặc nhũ tương CSS-1: 1.0 kg/m2",
                "dinh_bam_giua_cac_lop_BTN": "Nhũ tương CRS-1/CSS-1: 0.5 kg/m2",
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/vn-precast-manhole-tcvn10333")
    def get_vn_precast_manhole_resource() -> str:
        """Danh mục cấu kiện hố ga BTCT thành mỏng đúc sẵn Việt Nam (TCVN 10333-1,2,3:2014 & EN 124)."""
        data = {
            "tieu_chuan_ap_dung": [
                "TCVN 10333-1,2,3:2014 – Hố ga bê tông cốt thép thành mỏng đúc sẵn",
                "EN 124 – Nắp hố ga và song chắn rác gang cầu (C250, D400)",
            ],
            "cau_kien_ho_ga_tron_D1000_D1200_D1500": {
                "dot_day": "HG-DAY-D1000 (H=65cm), HG-DAY-D1200 (H=75cm), HG-DAY-D1500 (H=80cm)",
                "dot_than": "H = 100 / 75 / 50 / 25 cm",
                "co_con_hoac_tam_dan": "Cổ côn lệch tâm D/700 H=60cm; tự chuyển sang tấm đan phẳng BTCT H=20cm khi hố ga nông",
                "vong_dieu_chinh": "H = 10 / 8 / 6 cm (+1 vòng 10 cm dự phòng chỉnh cốt mặt đường)",
                "nap_gang_cau": {
                    "mat_duong_xe_chay": "NAP-GANG-D400-D700 (khung tròn D400 - 400 kN)",
                    "via_he_lat_gach": "NAP-GANG-D400-850x850 (khung vuông 850x850 nắp tròn D700)",
                    "cay_xanh_le_duong": "NAP-GANG-C250-D700 (C250 - 250 kN)",
                },
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    @mcp.resource("civil-qto://standards/vn-completeness-and-boq-rules")
    def get_vn_completeness_and_boq_rules_resource() -> str:
        """Quy tắc lập & kiểm toán dự toán, đo bóc khối lượng và thanh toán Phụ lục 03a tại Việt Nam."""
        data = {
            "van_ban_phap_ly": [
                "Thông tư 11/2021/TT-BXD – Hướng dẫn xác định và quản lý chi phí đầu tư xây dựng (cấu trúc VL - NC - MTC)",
                "Thông tư 12/2021/TT-BXD – Định mức dự toán xây dựng công trình (đơn vị bội số 100m, 100m2, 100m3, tấn, cái)",
                "Thông tư 13/2021/TT-BXD – Phương pháp đo bóc khối lượng công trình",
                "Nghị định 99/2021/NĐ-CP – Quản lý, thanh toán, quyết toán dự án sử dụng vốn đầu tư công (Phụ lục 03a)",
            ],
            "cau_truc_bang_du_toan_vn": ["STT", "Mã hiệu", "Nội dung công việc", "ĐVT", "Khối lượng", "Đơn giá VL", "Đơn giá NC", "Đơn giá MTC", "Thành tiền"],
            "bay_thuong_mai_pho_bien_vn": [
                "Báo giá chưa bao gồm thuế GTGT (VAT 8% / 10%)",
                "Đơn giá tại kho/nhà máy chưa bao gồm cước vận chuyển và chi phí cẩu hạ",
                "Yêu cầu tạm ứng / thanh toán 100% trước khi giao hàng",
                "Phí cọc pallet / hao mòn pallet không hoàn lại",
            ],
            "bieu_mau_thanh_toan": {
                "sheet_1": "1_PL03a_Thanh_Toan (Phụ lục 03a: Giá trị HĐ, Kỳ trước, Kỳ này, Lũy kế, Thu hồi tạm ứng, Bảo hành 5%, VAT 8%/10%, Chữ ký 3 bên)",
                "sheet_2": "2_Dien_Giai_Khoi_Luong (Bảng diễn giải khối lượng nghiệm thu / Nhật ký đo bóc)",
            },
        }
        return json.dumps(data, indent=2, ensure_ascii=False)

    # =========================================================================
    # MCP PROMPTS (5 One-Click Engineering Workflow Orchestrators - Việt hóa)
    # =========================================================================

    @mcp.prompt()
    def tender_full_audit(
        cad_file_path: str,
        boq_xlsx_path: str,
        project_profile: str = "VN_TCVN_TT12",
        locale: str = "vi",
    ) -> str:
        """Quy trình kiểm toán hồ sơ mời thầu trọn gói (3 bước HITL): Quét CAD VN-2000 + Kiểm toán BoQ + Phát hiện thiếu sót công nghệ TCVN + Sinh câu hỏi làm rõ HSDT (RFI)."""
        return (
            f"Thực hiện quy trình 3 bước HITL kiểm toán Hồ sơ Mời thầu Hạ tầng/Xây dựng (locale='{locale}', "
            f"project_profile='{project_profile}') cho:\n"
            f"- Bản vẽ CAD: `{cad_file_path}`\n"
            f"- Bảng tiên lượng / Dự toán Excel: `{boq_xlsx_path}`\n\n"
            "Thực hiện chính xác theo trình tự sau:\n"
            "1. Gọi `inspect_civil_dxf` trên file CAD để xác định hệ tọa độ (VN-2000 / hệ mét), tỷ lệ đơn vị, danh sách layer, block và lỗi vệ sinh bản vẽ.\n"
            "2. Gọi `inspect_and_audit_boq_xlsx` trên file Excel dự toán để trích xuất toàn bộ hạng mục hiển thị (loại bỏ sheet ẩn/dòng ẩn) và phát hiện lỗi công thức, số điền cứng, thiếu dải SUM.\n"
            f"3. Gọi `audit_technological_completeness` với `project_profile='{project_profile}'` và `locale='{locale}'` "
            "để rà soát 6 chuỗi công nghệ TCVN, phát hiện hạng mục bị thiếu (PS-1, PS-2...) và sinh danh sách Câu hỏi làm rõ HSDT (RFI).\n"
            "4. Tổng hợp **5 Nhóm Khối lượng Tổng quan Bắt buộc** (Diện tích mặt đường/vỉa hè m2, Số lượng hố ga/hố thu, Công trình đầu mối, Chiều dài tuyến ống m, Khối lượng đào đắp m3), "
            "liệt kê toàn bộ phát hiện và hỏi xác nhận danh sách layer CAD cần đo bóc tiếp."
        )

    @mcp.prompt()
    def roadworks_and_paving_qto(
        cad_file_path: str,
        pavement_preset: str = "VN_URBAN_ASPHALT_ROAD",
        locale: str = "vi",
    ) -> str:
        """Quy trình bóc tách khối lượng Đường & Vỉa hè chuẩn TCVN: Đo diện tích/bó vỉa + Tính các lớp áo đường BTNC/CPĐD + Lề/mương trắc ngang + Bản đồ kiểm tra HTML/SVG."""
        return (
            f"Thực hiện quy trình bóc tách khối lượng Đường bộ & Vỉa hè chuẩn TCVN (locale='{locale}') "
            f"cho bản vẽ `{cad_file_path}` sử dụng kết cấu mẫu `{pavement_preset}`:\n"
            "1. Gọi `inspect_civil_dxf` để xác nhận hệ tọa độ VN-2000 / tỷ lệ đơn vị và xác định các layer mặt đường, đảo giao thông cần trừ lỗ, bó vỉa.\n"
            "2. Gọi `measure_linear_and_area_features` để tính diện tích ròng chính xác (m2, trừ đảo và tự nối khe hở góc) và chiều dài bó vỉa (m, đã khử trùng nét).\n"
            "3. Gọi `calculate_pavement_layer_quantities` với diện tích ròng và chu vi mép mở rộng để tính m2, m3 đầm chặt, m3 đặt hàng (nhân hệ số lu lèn CPĐD) và khối lượng tấn (BTNC).\n"
            "4. Nếu có lề gia cố, taluy đắp/đào hoặc rãnh thoát nước biên, gọi thêm `calculate_cross_section_and_embankment_qto`.\n"
            f"5. Gọi `export_qto_visual_overlay` với `locale='{locale}'` để xuất bản đồ kiểm tra trực quan HTML/SVG."
        )

    @mcp.prompt()
    def utility_network_and_trench_qto(
        cad_file_path: str,
        manhole_catalog: str = "VN_TCVN_10333_PRECAST",
        pavement_box_deduction_m: float = 0.0,
        locale: str = "vi",
    ) -> str:
        """Quy trình bóc tách Hạ tầng Thoát nước & Đào rãnh ống chuẩn TCVN 4447 / TCVN 7957 / TCVN 10333: Trích xuất cao độ nắp/đáy + Tổ hợp đốt hố ga + Đào đắp rãnh & chống vách."""
        return (
            f"Thực hiện quy trình bóc tách Mạng lưới Thoát nước & Đào đắp rãnh ống chuẩn Việt Nam (locale='{locale}') "
            f"cho bản vẽ `{cad_file_path}` (danh mục hố ga=`{manhole_catalog}`, chiều dày kết cấu áo đường trừ đi={pavement_box_deduction_m} m):\n"
            "1. Gọi `inspect_civil_dxf` để kiểm tra các layer hố ga, tuyến cống/ống và ghi chú cao độ (CĐN/CĐĐ).\n"
            "2. Gọi `extract_utility_network_and_levels` để trích xuất toàn bộ hố ga (cao độ nắp, cao độ đáy, chiều sâu h1/h2) và các đoạn ống.\n"
            f"3. Gọi `optimize_precast_manhole_elements` với `catalog_profile='{manhole_catalog}'` để tổ hợp đốt đáy/thân/cổ côn/tấm đan/vòng điều chỉnh và nắp gang cầu D400.\n"
            "4. Gọi `calculate_trench_earthwork_and_bedding` với `standard_profile='VN_TCVN_4447_TT12'` để tính đào đất phân cấp chiều sâu, "
            "tách đào máy/đào thủ công, đệm cát/gối cống, lấp hoàn trả, vận chuyển đất thừa đổ bãi và diện tích chống vách (m2)."
        )

    @mcp.prompt()
    def supplier_bid_tabulation(
        package_name: str,
        quotes_description_or_paths: str,
        currency: str = "VND",
        locale: str = "vi",
    ) -> str:
        """Quy trình so sánh báo giá Nhà cung cấp (Chào giá cạnh tranh VNĐ): Quy đổi đơn giá về chân công trình + Phát hiện bẫy VAT/vận chuyển + Xuất Excel."""
        return (
            f"Lập Bảng So sánh Báo giá Nhà cung cấp (đơn giá thực tế về chân công trình) cho gói `{package_name}` ({currency}) "
            f"từ nguồn: {quotes_description_or_paths}\n\n"
            f"1. Gọi `compare_supplier_quotes_and_build_bid_tab` với `currency='{currency}'` và `locale='{locale}'` "
            "để quy đổi các báo giá (.xlsx, .pdf hoặc bảng số liệu) có tính đủ cước vận chuyển, cẩu hạ và phí pallet.\n"
            "2. Chỉ rõ Nhà cung cấp đề xuất trọn gói tối ưu vs phương án tách lẻ từng hạng mục, cảnh báo mọi bẫy thương mại "
            "(chưa gồm VAT 8%/10%, giá tại kho, tạm ứng 100%, phí neo xe) và xuất file `Bang_So_Sanh_Bao_Gia.xlsx`.\n"
            "3. Chuẩn bị danh sách `recommended_boq_pricings` để áp giá tự động vào file dự toán chính qua `apply_boq_modifications_and_pricing`."
        )

    @mcp.prompt()
    def monthly_progress_billing(
        contract_boq_xlsx_path: str,
        project_name: str,
        certificate_number: str = "Đợt 1 (Phụ lục 03a)",
        retention_percent: float = 5.0,
        advance_deduction_percent: float = 0.0,
        vat_percent: float = 8.0,
        currency: str = "VND",
        locale: str = "vi",
    ) -> str:
        """Quy trình lập Hồ sơ Thanh toán khối lượng hoàn thành theo Phụ lục 03a (Nghị định 99/2021/NĐ-CP) & Bảng diễn giải khối lượng nghiệm thu."""
        return (
            f"Lập Hồ sơ Thanh toán khối lượng hoàn thành theo mẫu Phụ lục 03a (NĐ 99/2021/NĐ-CP) và Bảng diễn giải khối lượng nghiệm thu "
            f"(`{certificate_number}`) cho dự án `{project_name}` từ file hợp đồng `{contract_boq_xlsx_path}`:\n"
            "1. Gọi `inspect_and_audit_boq_xlsx` để kiểm tra danh mục hạng mục hợp đồng và đơn giá hợp đồng.\n"
            f"2. Gọi `generate_progress_certificate` với `locale='{locale}'`, `currency='{currency}'`, `retention_percent={retention_percent}`, "
            f"`advance_deduction_percent={advance_deduction_percent}`, `vat_percent={vat_percent}` để tính lũy kế kỳ trước, kỳ này, đến kỳ này và giá trị đề nghị thanh toán.\n"
            "3. Cảnh báo các hạng mục vượt 100% khối lượng hợp đồng (khối lượng phát sinh cần lập phụ lục) và xuất file Excel 2 sheet "
            "(`1_PL03a_Thanh_Toan` và `2_Dien_Giai_Khoi_Luong`) có công thức động và khối chữ ký 3 bên (Nhà thầu – TVGS – Chủ đầu tư)."
        )
