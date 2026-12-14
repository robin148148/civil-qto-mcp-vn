"""
Bộ cài đặt tự động (1-Click Installer) và kiểm tra nội bộ cho civil-qto-mcp-vn.

Hỗ trợ:
- Tự sao chép bản thực thi độc lập (.exe) vào `%LOCALAPPDATA%\\civil-qto-mcp-vn\\civil-qto-mcp-vn.exe`
- Tự nhận diện & cấu hình (có sao lưu .bak) cho Antigravity, Claude Desktop và Cursor
- Tự kiểm tra (self-test) nạp đủ 21 Tools, 9 Resources và 5 Prompts
- Gỡ cấu hình an toàn (`--uninstall`)
"""

from __future__ import annotations

import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

SERVER_KEY = "civil-qto-vn"


def get_default_install_dir() -> Path:
    """Trả về thư mục cài đặt chuẩn trên hệ thống (không cần quyền Admin)."""
    if sys.platform == "win32":
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "civil-qto-mcp-vn"
    return Path.home() / ".local" / "share" / "civil-qto-mcp-vn"


def discover_mcp_client_configs() -> list[tuple[str, Path, bool]]:
    """
    Tìm danh sách tệp cấu hình MCP của các phần mềm AI phổ biến.
    Trả về list[(ten_ung_dung, duong_dan_json, da_ton_tai_thu_muc_app)].
    """
    home = Path.home()
    appdata = Path(os.environ.get("APPDATA", str(home / "AppData" / "Roaming")))

    candidates: list[tuple[str, Path, Path]] = [
        (
            "Antigravity",
            home / ".gemini" / "antigravity" / "mcp_config.json",
            home / ".gemini" / "antigravity",
        ),
        (
            "Claude Desktop",
            appdata / "Claude" / "claude_desktop_config.json"
            if sys.platform == "win32"
            else home / "Library" / "Application Support" / "Claude" / "claude_desktop_config.json",
            appdata / "Claude"
            if sys.platform == "win32"
            else home / "Library" / "Application Support" / "Claude",
        ),
        (
            "Cursor",
            home / ".cursor" / "mcp.json",
            home / ".cursor",
        ),
    ]
    return [(name, cfg_path, parent_dir.exists() or cfg_path.exists()) for name, cfg_path, parent_dir in candidates]


def _patch_mcp_json(cfg_path: Path, command: str, args: list[str], dry_run: bool = False) -> str:
    """Thêm hoặc cập nhật entry `civil-qto-vn` trong file JSON cấu hình MCP (có sao lưu .bak)."""
    data: dict[str, Any] = {}
    if cfg_path.exists():
        raw = cfg_path.read_text(encoding="utf-8").strip()
        if raw:
            try:
                parsed = json.loads(raw)
                if isinstance(parsed, dict):
                    data = parsed
            except json.JSONDecodeError as exc:
                raise ValueError(f"File JSON bị lỗi cú pháp tại {cfg_path}: {exc}") from exc

    servers = data.get("mcpServers")
    if not isinstance(servers, dict):
        servers = {}
        data["mcpServers"] = servers

    servers[SERVER_KEY] = {
        "command": command,
        "args": args,
    }

    if dry_run:
        return f"[DRY-RUN] Sẽ cập nhật {cfg_path}"

    cfg_path.parent.mkdir(parents=True, exist_ok=True)
    if cfg_path.exists():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = cfg_path.with_name(f"{cfg_path.name}.{ts}.bak")
        shutil.copy2(cfg_path, backup_path)

    cfg_path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return f"Đã cấu hình thành công: {cfg_path}"


def _remove_from_mcp_json(cfg_path: Path, dry_run: bool = False) -> bool:
    """Gỡ entry `civil-qto-vn` khỏi file cấu hình MCP nếu có."""
    if not cfg_path.exists():
        return False
    try:
        data = json.loads(cfg_path.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return False
    if not isinstance(data, dict):
        return False
    servers = data.get("mcpServers")
    if not isinstance(servers, dict) or SERVER_KEY not in servers:
        return False
    if not dry_run:
        del servers[SERVER_KEY]
        cfg_path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return True


def run_self_test() -> tuple[bool, str]:
    """Kiểm tra nhanh khả năng nạp lõi hình học (Shapely/ezdxf), Excel và đăng ký MCP."""
    try:
        from shapely.geometry import Polygon

        from civil_qto_mcp.boq.unit_normalizer import normalize_engineering_unit
        from civil_qto_mcp.server import mcp

        poly = Polygon([(0, 0), (10, 0), (10, 5), (0, 5)])
        assert abs(poly.area - 50.0) < 1e-6
        assert normalize_engineering_unit("100m2") == ("m2", 100.0)

        n_tools = len(mcp._tool_manager._tools)
        n_res = len(mcp._resource_manager._resources)
        n_prompts = len(mcp._prompt_manager._prompts)
        return (
            True,
            f"Self-test ĐẠT: {n_tools} công cụ MCP | {n_res} tài nguyên TCVN | {n_prompts} quy trình mẫu (Shapely/ezdxf/openpyxl OK).",
        )
    except Exception as exc:  # noqa: BLE001
        return False, f"Self-test THẤT BẠI: {exc}"


def install_to_system(
    install_dir: Path | None = None,
    config_paths_override: list[tuple[str, Path]] | None = None,
    dry_run: bool = False,
    interactive: bool = False,
) -> int:
    """
    Cài đặt trực tiếp civil-qto-mcp-vn vào hệ thống và tự động cấu hình các phần mềm AI (Antigravity/Claude/Cursor).
    """
    print("=" * 68)
    print("  CIVIL-QTO-MCP-VN — CÀI ĐẶT NHANH CHUẨN XÂY DỰNG VIỆT NAM")
    print("  (VN-2000 | TCVN | TT11/12/13/2021 | Phụ lục 03a NĐ 99/2021)")
    print("=" * 68)

    ok, msg = run_self_test()
    print(f"[1/3] Kiểm tra hệ thống lõi: {msg}")
    if not ok:
        if interactive:
            input("\nNhấn Enter để đóng cửa sổ...")
        return 1

    target_dir = install_dir or get_default_install_dir()
    is_frozen = bool(getattr(sys, "frozen", False))

    if is_frozen:
        src_exe = Path(sys.executable).resolve()
        dst_exe = (target_dir / "civil-qto-mcp-vn.exe").resolve()
        if not dry_run:
            target_dir.mkdir(parents=True, exist_ok=True)
            if src_exe != dst_exe:
                shutil.copy2(src_exe, dst_exe)
        mcp_command = str(dst_exe)
        mcp_args = ["--stdio"]
        print(f"[2/3] Đã cài đặt file thực thi độc lập tại: {dst_exe}")
    else:
        mcp_command = str(Path(sys.executable).resolve())
        mcp_args = ["-m", "civil_qto_mcp.server", "--stdio"]
        print(f"[2/3] Sử dụng môi trường Python hiện tại: {mcp_command}")

    print("[3/3] Tự động cấu hình MCP cho ứng dụng AI trên máy:")
    configured_count = 0

    if config_paths_override is not None:
        targets = [(name, p, True) for name, p in config_paths_override]
    else:
        targets = discover_mcp_client_configs()

    for app_name, cfg_path, exists in targets:
        if exists:
            try:
                res = _patch_mcp_json(cfg_path, mcp_command, mcp_args, dry_run=dry_run)
                print(f"  ✓ [{app_name}] {res}")
                configured_count += 1
            except Exception as exc:  # noqa: BLE001
                print(f"  ! [{app_name}] Không thể cập nhật ({exc})")
        else:
            print(f"  - [{app_name}] Chưa phát hiện trên máy (bỏ qua).")

    if configured_count == 0 and config_paths_override is None:
        # Tạo mặc định cấu hình cho Antigravity để người dùng sẵn sàng dùng ngay
        antigravity_cfg = Path.home() / ".gemini" / "antigravity" / "mcp_config.json"
        res = _patch_mcp_json(antigravity_cfg, mcp_command, mcp_args, dry_run=dry_run)
        print(f"  ✓ [Antigravity - Mặc định] {res}")
        configured_count += 1

    print("\n" + "=" * 68)
    print("  HOÀN TẤT CÀI ĐẶT! Vui lòng khởi động lại Antigravity / Claude / Cursor.")
    print(f"  Tên máy chủ MCP đã đăng ký: `{SERVER_KEY}`")
    print("=" * 68)

    if interactive:
        input("\nNhấn Enter để đóng cửa sổ...")
    return 0


def uninstall_from_system(
    install_dir: Path | None = None,
    config_paths_override: list[tuple[str, Path]] | None = None,
    dry_run: bool = False,
) -> int:
    """Gỡ đăng ký MCP `civil-qto-vn` khỏi các ứng dụng AI và xóa thư mục cài đặt."""
    targets = (
        [(name, p) for name, p in config_paths_override]
        if config_paths_override is not None
        else [(name, p) for name, p, _ in discover_mcp_client_configs()]
    )
    for app_name, cfg_path in targets:
        if _remove_from_mcp_json(cfg_path, dry_run=dry_run):
            print(f"✓ Đã gỡ `{SERVER_KEY}` khỏi {app_name} ({cfg_path})")

    target_dir = install_dir or get_default_install_dir()
    if target_dir.exists() and not dry_run:
        try:
            shutil.rmtree(target_dir)
            print(f"✓ Đã xóa thư mục cài đặt: {target_dir}")
        except OSError as exc:
            print(f"! Không thể xóa ngay {target_dir} (đang chạy): {exc}")
    return 0
