"""Script minh họa sinh bộ hồ sơ mẫu chuẩn Việt Nam từ civil-qto-mcp-vn."""

from __future__ import annotations

from pathlib import Path

import ezdxf

from civil_qto_mcp.boq.progress_billing_generator import generate_progress_certificate
from civil_qto_mcp.boq.supplier_bid_tabulator import compare_supplier_quotes_and_build_bid_tab
from civil_qto_mcp.cad.visual_overlay import export_qto_visual_overlay
from civil_qto_mcp.models.boq_models import (
    BidTabTargetItemInput,
    ProgressItemEntryInput,
    SupplierQuoteInput,
    SupplierQuoteLineInput,
)


def main() -> None:
    out_dir = Path(__file__).resolve().parent
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. Xuất Phụ lục 03a thanh toán (Nghị định 99/2021/NĐ-CP)
    generate_progress_certificate(
        progress_entries=[
            ProgressItemEntryInput(
                item_key="AD.23223",
                description="Rải thảm bê tông nhựa chặt BTNC 12.5 dày 5cm (TCVN 13567-1:2022)",
                unit="m2",
                contracted_quantity=2500.0,
                contracted_unit_price=280000.0,
                previous_cumulative_quantity=1000.0,
                current_period_quantity=1200.0,
                measurement_proof_formula="Đo bóc mặt bằng Km0+000 - Km0+200: 200m x 6.0m = 1,200 m2",
            ),
            ProgressItemEntryInput(
                item_key="AL.11121",
                description="Lắp đặt bó vỉa bê tông đúc sẵn M300 (23x26x100cm)",
                unit="md",
                contracted_quantity=400.0,
                contracted_unit_price=310000.0,
                previous_cumulative_quantity=200.0,
                current_period_quantity=230.0,
                measurement_proof_formula="Nghiệm thu tuyến trái + phải: 230 md (vượt 30 md phát sinh)",
            ),
        ],
        project_name="Nâng cấp, mở rộng Tuyến đường nội thị TP. Pleiku",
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
        output_xlsx_path=out_dir / "Phu_Luc_03a_Thanh_Toan_Mau.xlsx",
    )

    # 2. Xuất Bảng so sánh báo giá nhà cung cấp (VNĐ + phát hiện bẫy VAT/vận chuyển)
    compare_supplier_quotes_and_build_bid_tab(
        target_items=[
            BidTabTargetItemInput(
                item_id="VT-01",
                description="Gạch Block tự chèn M300 dày 8cm",
                unit="m2",
                required_quantity=600.0,
            ),
            BidTabTargetItemInput(
                item_id="VT-02",
                description="Bó vỉa bê tông đúc sẵn 23x26x100cm",
                unit="md",
                required_quantity=300.0,
            ),
        ],
        supplier_quotes=[
            SupplierQuoteInput(
                supplier_name="NCC Vật liệu Tây Nguyên A",
                quote_reference="BG-2026/01",
                lines=[
                    SupplierQuoteLineInput(item_id="VT-01", quoted_unit_price=165000.0),
                    SupplierQuoteLineInput(item_id="VT-02", quoted_unit_price=195000.0),
                ],
                freight_mode="PER_TRUCKLOAD",
                freight_rate=5500000.0,
                unloading_fee_per_pallet=150000.0,
                payment_terms="Thanh toán 100% trước khi giao hàng",
                notes_and_conditions="Đơn giá tại kho chưa bao gồm thuế VAT 8%, chưa gồm cẩu hạ hàng.",
            ),
            SupplierQuoteInput(
                supplier_name="NCC Bê tông Đúc sẵn Gia Lai B",
                quote_reference="BG-2026/02",
                lines=[
                    SupplierQuoteLineInput(item_id="VT-01", quoted_unit_price=192000.0),
                    SupplierQuoteLineInput(item_id="VT-02", quoted_unit_price=215000.0),
                ],
                freight_mode="INCLUDED",
                payment_terms="Thanh toán sau 30 ngày nghiệm thu",
            ),
        ],
        package_name="Gói vật tư Vỉa hè & Bó vỉa - Pleiku",
        currency="VND",
        locale="vi",
        output_xlsx_path=out_dir / "Bang_So_Sanh_Bao_Gia_Mau.xlsx",
    )

    # 3. Xuất Bản đồ kiểm tra trực quan QTO tiếng Việt (tọa độ VN-2000)
    dxf_m = out_dir / "mat_bang_vn2000_mau.dxf"
    doc = ezdxf.new("R2018")
    doc.header["$INSUNITS"] = 6
    msp = doc.modelspace()
    msp.add_lwpolyline(
        [(500200, 1546000), (500260, 1546000), (500260, 1546020), (500200, 1546020)],
        close=True,
        dxfattribs={"layer": "MAT_DUONG_BTN"},
    )
    msp.add_lwpolyline(
        [(500220, 1546006), (500230, 1546006), (500230, 1546014), (500220, 1546014)],
        close=True,
        dxfattribs={"layer": "DAO_CAY_XANH"},
    )
    msp.add_line((500200, 1546000), (500260, 1546000), dxfattribs={"layer": "BO_VIA"})
    msp.add_circle((500210, 1546002), radius=0.5, dxfattribs={"layer": "HO_GA"})
    doc.saveas(str(dxf_m))

    export_qto_visual_overlay(
        file_path=dxf_m,
        boundary_layers=["MAT_DUONG_BTN"],
        island_hole_layers=["DAO_CAY_XANH"],
        linear_layers=["BO_VIA"],
        point_layers=["HO_GA"],
        output_dir=out_dir,
        locale="vi",
    )

    for p in sorted(out_dir.iterdir()):
        print(f"{p.name}: {p.stat().st_size} bytes")


if __name__ == "__main__":
    main()
