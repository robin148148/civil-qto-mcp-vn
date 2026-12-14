# civil-qto-mcp (Phiên bản Việt hóa Chuẩn Việt Nam)

[![CI](https://github.com/robin148148/civil-qto-mcp-vn/actions/workflows/ci.yml/badge.svg)](https://github.com/robin148148/civil-qto-mcp-vn/actions/workflows/ci.yml)
[![Phiên bản gốc PyPI](https://img.shields.io/badge/Upstream%20PyPI-civil--qto--mcp%20v0.6.2-0284c7)](https://pypi.org/project/civil-qto-mcp/)
[![GitHub gốc](https://img.shields.io/badge/Upstream%20GitHub-LacziAS%2Fcivil--qto--mcp-181717)](https://github.com/LacziAS/civil-qto-mcp)
[![Giấy phép: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](https://www.python.org/)
[![MCP](https://img.shields.io/badge/MCP-21%20Tools%20%7C%209%20Resources%20%7C%205%20Prompts-10b981.svg)](https://modelcontextprotocol.io/)
[![Tests](https://img.shields.io/badge/pytest-56%20passed-brightgreen.svg)](tests/)

**Máy chủ Model Context Protocol (MCP) xác định (Deterministic) cho công tác Bóc tách Khối lượng Hạ tầng – Giao thông – San nền – Móng (`.dxf` / `.dwg` / `.pdf`) và Kiểm toán Dự toán / Tiên lượng / Thanh toán (`.xlsx` / `.xlsm`) – Việt hóa toàn diện theo Tiêu chuẩn & Định mức Xây dựng Việt Nam.**

> Phiên bản này được phát triển và Việt hóa từ dự án mã nguồn mở [`LacziAS/civil-qto-mcp`](https://github.com/LacziAS/civil-qto-mcp) (MIT License – Copyright © 2026 András Sándor Laczi), giữ **100% tương thích ngược** với các cấu hình quốc tế (`en` / `de` / `hu`), đồng thời chuyển mặc định sang chuẩn Việt Nam (`vi`, `VND`, `TCVN`, `TT11/12/13/2021/TT-BXD`, `NĐ 99/2021/NĐ-CP`).

---

## Điểm nổi bật của Phiên bản Chuẩn Việt Nam

| Nhóm nghiệp vụ | Chuẩn Việt Nam tích hợp |
| :--- | :--- |
| **Hệ tọa độ CAD & Khảo sát** | Tự động phát hiện hệ tọa độ quốc gia **VN-2000** (múi 3°/6°, cả trục chuẩn CAD và đảo trục trắc địa X/Y), cảnh báo sai lệch `$INSUNITS` (mm vs mét), lọc bỏ Paperspace và lỗi độ cao `Flying Z`. |
| **Đơn vị & Dự toán BoQ** | Chuẩn hóa đầy đủ đơn vị bội số theo **Thông tư 12/2021/TT-BXD** và **Thông tư 13/2021/TT-BXD** (`md`, `100m`, `100m2`, `100m3`, `10m3`, `tấn`, `tạ`, `cấu kiện`, `bộ`, `cái`, `hố ga`, `ca máy`, `trọn gói`). Đọc chuẩn bảng dự toán **G8, Eta, F1, Acitt, HSDT** với cấu trúc 3 thành phần **VL – NC – MTC** (**Thông tư 11/2021/TT-BXD**). |
| **Ký hiệu Hạ tầng & Trắc dọc** | Tự động bóc tách cao độ nắp/đáy tiếng Việt (`CĐN`, `CĐĐ`, `Cốt nắp`, `Cốt đáy`, `HG`, `HGT`, `BTCT`, `uPVC`, `HDPE`, `PPR`, `Gang cầu`), không nhầm lẫn `D100`/`D150` ống nhựa. Đọc trắc dọc tiếng Việt (`Lý trình`, `Km0+120`, `Cao độ tự nhiên`, `Cao độ đáy cống`, `Giao cắt công trình ngầm`). |
| **Kết cấu Áo đường & Vỉa hè** | Tích hợp sẵn 3 bộ kết cấu chuẩn **TCVN 13567-1:2022, TCVN 8859:2023, TCVN 8858:2023, TCVN 6476:1999**: `VN_URBAN_ASPHALT_ROAD` (BTNC 12.5 + BTNC 19 + CPĐD loại I/II + Vải địa ART12), `VN_HEAVY_ROAD_CTB` (có CPĐD gia cố xi măng), và `VN_SIDEWALK_TERRAZZO_BLOCK`. |
| **Đào rãnh ống & Hố ga đúc sẵn** | Tích hợp `VN_TCVN_4447_TT12` (**TCVN 4447:2012**, **TCVN 7957:2023**) và danh mục hố ga BTCT thành mỏng đúc sẵn `VN_TCVN_10333_PRECAST` (**TCVN 10333:2014**, D1000/D1200/D1500, hố thu nước mưa, nắp gang cầu D400/C250). |
| **Kiểm toán Thiếu sót Công nghệ** | Profile `VN_TCVN_TT12` quét 6 chuỗi công nghệ (Bê tông nhựa, Vỉa hè/Bó vỉa, Thoát nước tự chảy, Cấp nước áp lực/PCCC, Móng BTCT, Nền nhà xưởng) để phát hiện công tác bị bỏ sót (tưới dính bám, cắt mạch nhựa, bó vỉa, thiếu nắp hố ga, bọc bê tông cống nông, thử áp, bê tông lót M100, cắt khe co giãn) và tự sinh **Câu hỏi làm rõ HSDT (RFI)** tiếng Việt. |
| **Đơn giá & So sánh Báo giá VNĐ** | Bộ đơn giá tham khảo Tier-3 theo **VNĐ** (tách VL – NC – MTC), định tuyến 3 vùng **Miền Bắc – Miền Trung & Tây Nguyên (Gia Lai/Đà Nẵng) – Miền Nam**, phát hiện bẫy báo giá Việt Nam (**chưa gồm VAT 8%/10%**, **giá tại kho/chưa cẩu hạ**, **tạm ứng 100%**, **cọc pallet**, **phí neo xe**), xuất `Bang_So_Sanh_Bao_Gia.xlsx`. |
| **Thanh toán Phụ lục 03a** | Xuất tự động bộ hồ sơ Excel 2 sheet chuẩn **Nghị định 99/2021/NĐ-CP**: `1_PL03a_Thanh_Toan` (có công thức động, thu hồi tạm ứng, bảo hành 5%, VAT 8%/10%, khối chữ ký 3 bên **Nhà thầu – TVGS – Chủ đầu tư**) và `2_Dien_Giai_Khoi_Luong`. |
| **Bản đồ Trực quan HTML/SVG** | Hỗ trợ `locale="vi"` mặc định cho bản đồ kiểm tra diện tích ròng, lỗ trừ đảo, tuyến dài và nút hố ga. |

---

## Danh mục 21 Công cụ MCP

| # | Tên công cụ | Nhóm | Chức năng chính |
| :-: | :--- | :---: | :--- |
| 1 | `inspect_civil_dxf` | Khảo sát CAD | Kiểm tra hệ tọa độ (**VN-2000** / EOV / hệ mét), đơn vị, layer, block, text và lỗi CAD (`Flying Z`, trùng nét, hở góc). |
| 2 | `measure_linear_and_area_features` | Bóc tách 2D | Đo chiều dài (khử trùng nét, cung tròn `bulge`) và diện tích ròng (trừ lỗ/đảo không trừ đúp trên `HATCH`, tự nối khe hở góc). |
| 3 | `extract_utility_network_and_levels` | Hạ tầng ngầm | Trích xuất hố ga (`CĐN`/`CĐĐ`, `ATTRIB`/`LEADER`/`MLEADER`/bảng thống kê), tuyến ống (`BTCT`, `uPVC`, `HDPE`) và đào đắp rãnh. |
| 4 | `inspect_and_audit_boq_xlsx` | Kiểm toán BoQ | Đọc file dự toán `.xlsx`/`.xlsm` (loại bỏ sheet ẩn & dòng ẩn), nhận diện cột G8/Eta/F1/HSDT (VL-NC-MTC) và bắt 5 loại lỗi công thức. |
| 5 | `compare_qto_with_boq` | Đối chiếu | Đối chiếu khối lượng CAD vs Tiên lượng Excel, tự quy đổi đơn vị bội số (`100m2`, `100m3`, `md`, `tấn`, `bộ`). |
| 6 | `convert_dwg_to_dxf` | Chuyển đổi CAD | Chuyển hàng loạt `.dwg` sang `.dxf` (nhận diện phiên bản `AC1015`..`AC1032`, cache SHA-256). |
| 7 | `optimize_precast_manhole_elements` | Hố ga đúc sẵn | Tổ hợp đốt đáy/thân/cổ côn/tấm đan/vòng điều chỉnh & nắp gang D400/C250 theo **TCVN 10333:2014** (`VN_TCVN_10333_PRECAST`). |
| 8 | `calculate_pavement_layer_quantities` | Áo đường | Tính m2, m3 đầm chặt, m3 đặt hàng (hệ số lu lèn) & tấn cho `VN_URBAN_ASPHALT_ROAD`, `VN_HEAVY_ROAD_CTB`, `VN_SIDEWALK_TERRAZZO_BLOCK`. |
| 9 | `convert_vector_pdf_to_dxf` | Nhập PDF | Chuyển bản vẽ PDF vector sang DXF và hiệu chuẩn tỷ lệ từ khung tên hoặc kích thước chuẩn. |
| 10 | `extract_longitudinal_profile_data` | Trắc dọc | Đọc bảng trắc dọc tiếng Việt (`Lý trình`, `Cao độ tự nhiên`, `Cao độ đáy cống`), tính đào máy/thủ công, chống vách, bọc bê tông đoạn chôn nông. |
| 11 | `apply_boq_modifications_and_pricing` | Ghi Dự toán | Ghi đơn giá, điều chỉnh khối lượng, chèn dòng phát sinh (`PHAT_SINH`, `PHAT_SINH_TANG_GIAM`), tự cập nhật dải `SUM` và cache XML. |
| 12 | `export_qto_visual_overlay` | Kiểm tra trực quan | Xuất bản đồ tương tác `.html` + `.svg` tiếng Việt hiển thị đa giác ròng, đảo trừ lỗ, tuyến và hố ga. |
| 13 | `audit_technological_completeness` | Kiểm toán công nghệ | Rà soát 6 chuỗi công nghệ TCVN, phát hiện công tác thiếu (`PS-1`, `PS-2`...) và sinh Câu hỏi làm rõ HSDT (RFI). |
| 14 | `calculate_foundation_and_slab_qto` | Kết cấu Móng | Tính bê tông móng, bê tông lót (+10cm mỗi bên), ván khuôn, cốt thép, đào hố móng, xốp cách nhiệt, cắt khe co giãn nền xưởng. |
| 15 | `match_prices_and_generate_rfq` | Áp giá & RFQ | Khớp đơn giá 3 cấp (CSDL nội bộ / Báo giá NCC / Đơn giá tham khảo VNĐ 3 miền) và chia 6 gói yêu cầu báo giá. |
| 16 | `calculate_tin_earthwork_volumes` | San nền 3D TIN | Tính bóc hữu cơ, đào/đắp cân bằng đất 3D Delaunay TIN (có trừ chiều dày áo đường và chia đường không đào không đắp) từ CAD hoặc Civil 3D LandXML. |
| 17 | `compare_drawing_and_boq_revisions` | So sánh phiên bản | So sánh Thiết kế (`R0`) vs Hoàn công/Điều chỉnh (`R1`) cả bản vẽ CAD lẫn Excel dự toán, tự tạo danh sách phát sinh tăng/giảm. |
| 18 | `calculate_trench_earthwork_and_bedding` | Đào đắp rãnh ống | Tính đào rãnh & hố ga phân cấp chiều sâu (`VN_TCVN_4447_TT12`), tách máy/thủ công, đệm cát, chiếm chỗ ống/hố ga, lấp hoàn trả, đổ thải & chống vách. |
| 19 | `compare_supplier_quotes_and_build_bid_tab` | So sánh báo giá | Quy đổi nhiều báo giá về đơn giá chân công trình (VNĐ), phát hiện bẫy VAT/vận chuyển/pallet, xuất `Bang_So_Sanh_Bao_Gia.xlsx`. |
| 20 | `calculate_cross_section_and_embankment_qto` | Trắc ngang đường | Tính lề gia cố (có nêm taluy), diện tích mái taluy nghiêng, phủ đất hữu cơ, trồng cỏ, đào/gia cố rãnh thoát nước biên. |
| 21 | `generate_progress_certificate` | Thanh toán PL03a | Lập **Phụ lục 03a (NĐ 99/2021/NĐ-CP)** & **Bảng diễn giải khối lượng** (Excel 2 sheet công thức động, VAT 8%/10%, bảo hành 5%, chữ ký 3 bên). |

### 9 Tài nguyên MCP (MCP Resources) & 5 Quy trình 1-Click (MCP Prompts)
- **4 Resources Chuẩn Việt Nam mới:**
  - `civil-qto://standards/vn-tcvn-earthwork-trench`
  - `civil-qto://standards/vn-pavement-tcvn`
  - `civil-qto://standards/vn-precast-manhole-tcvn10333`
  - `civil-qto://standards/vn-completeness-and-boq-rules`
- **5 Resources quốc tế gốc (giữ nguyên tương thích):** `en1610-trench-widths`, `pavement-densities-and-factors`, `precast-manhole-catalogs`, `technological-completeness-chains`, `hitl-3-step-protocol`.
- **5 Prompts Việt hóa:** `tender_full_audit`, `roadworks_and_paving_qto`, `utility_network_and_trench_qto`, `supplier_bid_tabulation`, `monthly_progress_billing`.

---

## Hướng dẫn Cài đặt & Sử dụng nhanh

### Cách 1 (Đơn giản nhất trên Windows): Tải 1 file cài đặt độc lập (Không cần Python / Git)

Tải trực tiếp từ trang **[GitHub Releases](https://github.com/robin148148/civil-qto-mcp-vn/releases/latest)**:

1. **File `.exe` độc lập (`civil-qto-mcp-vn.exe` ~40 MB – Chạy hoàn toàn offline):**
   - Tải **`civil-qto-mcp-vn.exe`** về máy và **bấm đúp trực tiếp**.
   - Chương trình tự kiểm tra lõi CAD/Excel, tự sao chép vào `%LOCALAPPDATA%\civil-qto-mcp-vn\` và **tự động cấu hình MCP** (có sao lưu `.bak`) cho **Antigravity, Claude Desktop, Cursor**.
   - Các lệnh hỗ trợ thêm: `--install`, `--uninstall`, `--self-test`, `--version`, `--stdio`.
2. **Hoặc file cài đặt siêu nhẹ [`Cai_Dat_Nhanh.bat`](Cai_Dat_Nhanh.bat) (~4 KB):**
   - Tải file **`Cai_Dat_Nhanh.bat`** và **bấm đúp** — tự động tải bản mới nhất từ GitHub, cài `uv`/Python ngầm, cài thư viện và cấu hình MCP trọn gói.

### Cách 2: Chạy trực tiếp từ GitHub bằng `uvx` (Không cần clone)

Thêm vào tệp cấu hình `mcp_config.json` của **Antigravity / Claude Desktop / Cursor**:

```json
{
  "mcpServers": {
    "civil-qto-vn": {
      "command": "uvx",
      "args": [
        "--from",
        "git+https://github.com/robin148148/civil-qto-mcp-vn.git",
        "civil-qto-mcp"
      ]
    }
  }
}
```

Hoặc cài nhanh cho **Claude Code CLI**:

```bash
claude mcp add civil-qto-vn -- uvx --from git+https://github.com/robin148148/civil-qto-mcp-vn.git civil-qto-mcp
```

### Cách 3: Clone mã nguồn cục bộ (Windows / macOS / Linux)

```bash
git clone https://github.com/robin148148/civil-qto-mcp-vn.git
cd civil-qto-mcp-vn
python -m venv .venv
```

Kích hoạt và cài đặt phụ thuộc:

- **Windows (PowerShell):**
  ```powershell
  .\.venv\Scripts\python.exe -m pip install -e ".[dev]"
  .\.venv\Scripts\pytest.exe -v
  .\.venv\Scripts\ruff.exe check src tests examples_vn
  ```
- **macOS / Linux:**
  ```bash
  source .venv/bin/activate
  pip install -e ".[dev]"
  pytest -v
  ruff check src tests examples_vn
  ```

Cấu hình `mcp_config.json` chạy từ mã nguồn cục bộ (xem thêm [`mcp_config.snippet.json`](mcp_config.snippet.json)):

```json
{
  "mcpServers": {
    "civil-qto-vn": {
      "command": "/path/to/civil-qto-mcp-vn/.venv/Scripts/python.exe",
      "args": ["-m", "civil_qto_mcp.server"]
    }
  }
}
```

### Sinh nhanh bộ hồ sơ mẫu chuẩn Việt Nam

```bash
python examples_vn/generate_vn_samples.py
```

Bộ hồ sơ mẫu sẵn có trong thư mục [`examples_vn/`](examples_vn/):
- `Phu_Luc_03a_Thanh_Toan_Mau.xlsx` – Phụ lục 03a (NĐ 99/2021) + Bảng diễn giải khối lượng
- `Bang_So_Sanh_Bao_Gia_Mau.xlsx` – Bảng so sánh báo giá NCC (VNĐ + phát hiện bẫy VAT/vận chuyển)
- `mat_bang_vn2000_mau_qto_overlay.html` – Bản đồ trực quan kiểm tra bóc tách QTO (tọa độ VN-2000)

---

## Giấy phép & Ghi nhận (License & Attribution)

Phát hành theo giấy phép [MIT License](LICENSE).
- **Tác giả & Dự án gốc:** Copyright (c) 2026 András Sándor Laczi — [`LacziAS/civil-qto-mcp`](https://github.com/LacziAS/civil-qto-mcp)
- **Phiên bản Việt hóa chuẩn Việt Nam:** [`robin148148/civil-qto-mcp-vn`](https://github.com/robin148148/civil-qto-mcp-vn)
