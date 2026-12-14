"""Entrypoint đóng gói file thực thi độc lập (.exe) bằng PyInstaller cho civil-qto-mcp-vn."""

from __future__ import annotations

from civil_qto_mcp.server import main

if __name__ == "__main__":
    main()
