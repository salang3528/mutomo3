from __future__ import annotations

import argparse
import os
import sys
import traceback
import tkinter as tk
from datetime import datetime
from tkinter import simpledialog

# 실행 형태별 import 처리
# - python -m mutomo3.cli : 상대 import가 정상
# - PyInstaller EXE       : mutomo3 패키지 import가 정상 (onefile/onedir 모두)
# - cli.py를 파일로 직접 실행: 폴더를 sys.path에 넣고 absolute import로 대체
try:
    from .build_master import build_master_xlsx
    from .make_search_excel import make_search_template
    from .shipping import make_shipping_list
    from .search_exporter import export_search_result
except Exception:
    try:
        from mutomo3.build_master import build_master_xlsx
        from mutomo3.make_search_excel import make_search_template
        from mutomo3.shipping import make_shipping_list
        from mutomo3.search_exporter import export_search_result
    except Exception:
        current_dir = os.path.dirname(os.path.abspath(__file__))
        parent_dir = os.path.dirname(current_dir)
        if parent_dir not in sys.path:
            sys.path.insert(0, parent_dir)
        from mutomo3.build_master import build_master_xlsx
        from mutomo3.make_search_excel import make_search_template
        from mutomo3.shipping import make_shipping_list
        from mutomo3.search_exporter import export_search_result


def _frozen() -> bool:
    return getattr(sys, "frozen", False)


def _frozen_log(msg: str) -> None:
    """EXE 문제 추적용(바탕화면 앱은 콘솔이 없음)."""
    if not _frozen():
        return
    try:
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        log_dir = os.path.join(base, "Mutomo3_Search")
        os.makedirs(log_dir, exist_ok=True)
        log_path = os.path.join(log_dir, "run.log")
        line = f"{datetime.now().isoformat(timespec='seconds')} {msg}\n"
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(line)
    except OSError:
        pass


def _message_box(msg: str, title: str = "Mutomo3 주문 검색", *, error: bool = False) -> None:
    """EXE(console=False)에서는 print가 보이지 않으므로 Windows 메시지 상자로 안내."""
    if sys.platform != "win32":
        print(msg)
        return
    try:
        import ctypes

        # MB_ICONHAND / MB_ICONINFORMATION + MB_TOPMOST(0x40000)
        flags = (0x10 if error else 0x40) | 0x40000
        ctypes.windll.user32.MessageBoxW(None, msg, title, flags)
    except Exception:
        print(msg)


def _resolve_master_path(out_arg: str) -> str:
    """상대 경로 master 탐색. dist 단독 배포를 위해 EXE 폴더(output/)를 우선."""
    if os.path.isabs(out_arg):
        return out_arg

    seen: set[str] = set()
    ordered: list[str] = []

    def add(p: str) -> None:
        ap = os.path.abspath(p)
        if ap not in seen:
            seen.add(ap)
            ordered.append(ap)

    if _frozen():
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        project_root = os.path.dirname(exe_dir)
        add(os.path.join(exe_dir, out_arg))
        add(os.path.join(project_root, out_arg))
    add(os.path.join(os.getcwd(), out_arg))

    d = os.path.dirname(os.path.abspath(__file__))
    while True:
        add(os.path.join(d, out_arg))
        parent = os.path.dirname(d)
        if parent == d:
            break
        d = parent

    found = [p for p in ordered if os.path.isfile(p)]
    fallback = os.path.abspath(os.path.join(os.getcwd(), out_arg))
    if not found:
        return fallback
    if _frozen():
        chosen = found[0]
        _frozen_log(f"master={chosen}")
        return chosen
    return max(found, key=os.path.getmtime)


def prompt_for_search_name() -> str | None:
    """
    GUI 입력창을 띄워 검색할 이름을 입력받습니다.
    """
    try:
        root = tk.Tk()
        root.withdraw()  # 메인 윈도우는 숨김
        # 최상단에 창이 뜨도록 설정
        root.attributes("-topmost", True)

        name = simpledialog.askstring(
            "Mutomo3 주문 검색", "검색할 이름을 입력하세요\n(여러 명일 경우 쉼표로 구분)"
        )
        root.destroy()
        return name
    except Exception as e:
        _frozen_log(f"tkinter error: {e!r}\n{traceback.format_exc()}")
        if _frozen():
            _message_box(f"입력창을 띄울 수 없습니다.\n{e}", error=True)
        raise


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Build master.xlsx from order_list/*.xlsx")
    p.add_argument("--order-list-dir", default="order_list", help="Input directory (default: order_list)")
    p.add_argument("--out", default=os.path.join("output", "master.xlsx"), help="Output xlsx path")
    p.add_argument("--make-search-template", action="store_true", help="Also write output/search_dashboard.xlsx")
    p.add_argument("--make-shipping-list", action="store_true", help="Also write output/today_shipping.xlsx")
    p.add_argument("--search", type=str, help="Search for a recipient and export to a separate xlsx file")
    p.add_argument("--apply-sold", type=str, help="Apply sold marks from a SearchResult_*.xlsx file to master.xlsx")
    p.add_argument("--out-dir", type=str, help="Output directory (uses --out folder by default)")
    args = p.parse_args(argv)

    if _frozen():
        _frozen_log(f"start argv={sys.argv!r} cwd={os.getcwd()!r}")

    # 0. 판매 체크 반영
    if args.apply_sold:
        from .apply_sold import apply_sold_marks

        try:
            master_path = _resolve_master_path(args.out)
            if not os.path.isfile(master_path):
                raise FileNotFoundError(f"master 파일이 없습니다:\n{master_path}")
            updated = apply_sold_marks(master_path, args.apply_sold)
            print(f"OK: updated sold marks in master.xlsx (rows={updated})")
            return 0
        except Exception as e:
            print(f"Error during apply-sold: {e}")
            if _frozen():
                tb = traceback.format_exc()
                _frozen_log(f"apply-sold error: {e!r}\n{tb}")
                _log_hint = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Mutomo3_Search", "run.log")
                _message_box(f"{e}\n\n자세한 내용: {_log_hint}", error=True)
            return 1

    # 1. 검색 기능 우선 처리
    # - EXE(바탕화면 앱): 검색창을 띄워 검색만 수행
    # - CLI/스크립트: --search 를 준 경우에만 검색 (빌드 명령이 GUI 입력창에 막히지 않게)
    search_name = (args.search or "").strip() if args.search else ""
    if not search_name and _frozen() and args.search is None:
        raw = prompt_for_search_name()
        search_name = (raw or "").strip()

    if search_name:
        try:
            master_path = _resolve_master_path(args.out)
            if not os.path.isfile(master_path):
                raise FileNotFoundError(f"master 파일이 없습니다:\n{master_path}")
            # 검색 결과는 master와 같은 폴더(보통 output/)에 저장
            res_path = export_search_result(
                master_path, search_name, os.path.dirname(master_path)
            )
            print(f"OK: Search result exported to {res_path}")
            # 결과 폴더 자동 열기 (Windows)
            if sys.platform == "win32":
                os.startfile(os.path.dirname(res_path))
            return 0
        except Exception as e:
            print(f"Error during search: {e}")
            if _frozen():
                tb = traceback.format_exc()
                _frozen_log(f"search error: {e!r}\n{tb}")
                _log_hint = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Mutomo3_Search", "run.log")
                _message_box(f"{e}\n\n자세한 내용: {_log_hint}", error=True)
            return 1

    # 검색만 하는 EXE: 취소 시 조용히 종료 (예전에는 여기서 master 빌드로 넘어가 바로 닫힘)
    if _frozen():
        return 0

    # 2. 일반 빌드 작업 처리 (python -m mutomo3.cli 로 취소한 뒤 빌드하는 흐름)
    build_master_xlsx(args.order_list_dir, args.out)
    print(f"OK: wrote {args.out}")
    out_dir = os.path.abspath(args.out_dir) if args.out_dir else (os.path.dirname(os.path.abspath(args.out)) or os.getcwd())
    if args.make_search_template:
        dash_path = os.path.join(out_dir, "search_dashboard.xlsx")
        make_search_template(dash_path)
        print(f"OK: wrote {dash_path}")
    if args.make_shipping_list:
        ship_path = os.path.join(out_dir, "today_shipping.xlsx")
        make_shipping_list(args.out, ship_path)
        print(f"OK: wrote {ship_path}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as e:
        if _frozen():
            _frozen_log(f"fatal: {e!r}\n{traceback.format_exc()}")
            _hint = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Mutomo3_Search", "run.log")
            _message_box(f"{e}\n\n로그: {_hint}", error=True)
        raise

