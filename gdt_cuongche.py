#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tra cứu NNT có quyết định cưỡng chế nợ thuế - https://www.gdt.gov.vn/wps/portal/Home/nt/cc

Cách hoạt động (mô phỏng thao tác thủ công trên trình duyệt):
  1. Đọc danh sách MST từ file Excel (sheet CUONG CHE THUE, cột "Mã số thuế").
  2. Mở trình duyệt Chromium (có giao diện) bằng Playwright, vào trang tra cứu.
  3. Với mỗi MST: điền MST -> OCR captcha (tối đa 2 lần) -> tool bấm "Tìm kiếm", đọc bảng
     kết quả (kể cả nhiều trang), chụp ảnh màn hình.
  4. Ghi kết quả ra Excel theo đúng cột của sheet mẫu. Có checkpoint nên chạy lại sẽ bỏ qua MST đã xong.

Luồng OCR captcha (hoàn toàn tự động, không nhập tay):
  - Số worker và số lần retry OCR do người dùng thiết lập lúc chạy (--workers, --retries;
    nếu không truyền sẽ được hỏi ngay khi khởi động). Tổng số lần OCR cho mỗi MST = retries + 1.
  - Web báo "Mã xác nhận không hợp lệ!" -> lấy captcha mới và OCR lại, tối đa retries lần.
    Hết lượt vẫn sai -> BỎ QUA MST đó (không checkpoint) và sang MST kế tiếp.
  - Web báo "Không tìm thấy kết quả phù hợp" -> bỏ qua MST đó, sang MST kế tiếp (không tính lỗi OCR).
  - Phản hồi không nhận ra (lỗi mạng, web đổi giao diện) -> tính như một lần thất bại và retry.
"""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import re
import sys
import threading
import unicodedata
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

URL = "https://www.gdt.gov.vn/wps/portal/Home/nt/cc"

HEADERS = [
    "STT", "Mã số thuế", "Tên NTT", "Số QĐ cưỡng chế", "Ngày ban hành QĐ cưỡng chế",
    "CQT", "Số tiền cưỡng chế(VND)", "Biện pháp cưỡng chế",
    "Thông báo ngừng sử dụng hóa đơn", "Hiệu lực từ", "Hiệu lực đến",
    "Thời gian thực hiện cưỡng chế", "Trạng thái QĐCC", "Ảnh tham chiếu", "Cập nhật lúc",
]
NO_DATA_TEXT = "Không có QĐ cưỡng chế"
MODEL_DIR = Path(__file__).resolve().parent / "model"


# ----------------------------------------------------------------------------- parsing
def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def parse_results(html: str):
    """Trả về list các dòng (12 giá trị, bỏ cột STT của web) từ bảng kết quả."""
    soup = BeautifulSoup(html, "html.parser")
    table = soup.select_one("table.ta_border")
    if not table:
        return []
    rows = []
    for tr in table.find_all("tr"):
        tds = tr.find_all("td", recursive=False)
        if len(tds) != 13:
            continue
        vals = [_clean(td.get_text(" ")) for td in tds]
        rows.append(vals[1:])  # bỏ STT, sẽ đánh lại
    return rows


def parse_total_pages(html: str) -> int:
    soup = BeautifulSoup(html, "html.parser")
    nav = soup.select_one("#tableNavigator")
    if not nav:
        return 1
    nums = [int(n) for n in re.findall(r"\d+", nav.get_text(" "))]
    return max(nums) if nums else 1


def _fold(text: str) -> str:
    """Bỏ dấu tiếng Việt + chữ thường để so khớp thông báo của web ổn định."""
    text = unicodedata.normalize("NFD", text or "").replace("đ", "d").replace("Đ", "D")
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", text).strip().lower()


# Thông báo của website (đã bỏ dấu, chữ thường)
MSG_INVALID_CAPTCHA = "ma xac nhan khong hop le"   # "Mã xác nhận không hợp lệ!"
MSG_NO_RESULT = "khong tim thay ket qua"           # "Không tìm thấy kết quả phù hợp"


def classify_response(html: str):
    """Phân loại phản hồi sau khi gửi form.

    Trả về (loại, rows):
      table            - có bảng kết quả
      captcha_invalid  - web báo "Mã xác nhận không hợp lệ!"
      no_result        - web báo "Không tìm thấy kết quả phù hợp" (CAPTCHA đã được chấp nhận)
      unknown          - không nhận ra phản hồi (lỗi mạng, web đổi giao diện...)
    """
    rows = parse_results(html)
    if rows:
        return "table", rows
    soup = BeautifulSoup(html, "html.parser")
    box = soup.select_one(".ckCtn")
    text = _fold(box.get_text(" ")) if box else ""
    if MSG_INVALID_CAPTCHA in text:
        return "captcha_invalid", []
    if MSG_NO_RESULT in text:
        return "no_result", []
    return "unknown", []


def visible_hint(html: str) -> str:
    """Đoạn text ngắn gần form để người dùng biết web báo gì (sai captcha / không có dữ liệu...)."""
    soup = BeautifulSoup(html, "html.parser")
    for t in soup(["script", "style", "select", "option"]):
        t.decompose()
    node = soup.select_one(".lotusWidgetBody1") or soup
    txt = _clean(node.get_text(" "))
    return txt[:300]


# ----------------------------------------------------------------------------- excel
def read_msts(path: Path, sheet: str):
    wb = load_workbook(path)
    ws = wb[sheet]
    col = None
    for c in range(1, ws.max_column + 1):
        if "mã số thuế" in str(ws.cell(1, c).value or "").lower():
            col = c
            break
    if col is None:
        sys.exit(f"Không tìm thấy cột 'Mã số thuế' ở dòng 1 của sheet {sheet}")
    seen, out = set(), []
    for r in range(2, ws.max_row + 1):
        v = str(ws.cell(r, col).value or "").strip()
        if v and v not in seen:
            seen.add(v)
            out.append(v)
    return out


def write_excel(src: Path, sheet: str, dst: Path, order, progress):
    wb = load_workbook(src)
    ws = wb[sheet]
    ws.delete_rows(2, ws.max_row)
    for c, h in enumerate(HEADERS, 1):
        ws.cell(1, c, h).font = Font(bold=True)
    r, stt = 2, 1
    for mst in order:
        info = progress.get(mst)
        if not info:
            ws.cell(r, 1, stt); ws.cell(r, 2, mst); stt += 1; r += 1
            continue
        rows = info["rows"] or [[mst, "", "", "", "", "", "", "", "", "", "", NO_DATA_TEXT]]
        for vals in rows:
            ws.cell(r, 1, stt); stt += 1
            for i, v in enumerate(vals):
                cell = ws.cell(r, 2 + i, v)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(r, 2, mst)  # luôn giữ MST đã tra
            if info.get("shot"):
                c = ws.cell(r, 14, Path(info["shot"]).name)
                c.hyperlink = info["shot"]
                c.font = Font(color="0563C1", underline="single")
            ws.cell(r, 15, info["at"])
            r += 1
    for col, w in zip("ABCDEFGHIJKLMNO", [6, 14, 40, 20, 14, 24, 16, 40, 18, 12, 12, 16, 14, 26, 18]):
        ws.column_dimensions[col].width = w
    wb.save(dst)


# ----------------------------------------------------------------------------- browser
class CaptchaOCR:
    """Đọc CAPTCHA bằng model ONNX có sẵn trong thư mục model/."""

    def __init__(self, model_dir: Path = MODEL_DIR):
        import numpy as np
        import onnxruntime as ort
        from PIL import Image

        config = json.loads((model_dir / "model_config.json").read_text(encoding="utf-8"))
        self.width = int(config["width"])
        self.height = int(config["height"])
        self.vocabulary = config["vocabulary"]
        self.blank_index = self.vocabulary.index("")
        self.np = np
        self.Image = Image
        self.session = ort.InferenceSession(str(model_dir / "captcha.onnx"), providers=["CPUExecutionProvider"])
        self.input_name = self.session.get_inputs()[0].name

    def recognize(self, image_path: Path):
        image = self.Image.open(image_path).convert("L").resize((self.width, self.height))
        arr = self.np.asarray(image, dtype=self.np.float32) / 255.0
        # This ONNX model expects [batch, width, height, channel] = [N, 200, 50, 1].
        # The source image array is [height, width], so transpose it before batching.
        inp = arr.T[self.np.newaxis, :, :, self.np.newaxis]
        logits = self.session.run(None, {self.input_name: inp})[0]
        probs = self.np.exp(logits - logits.max(axis=-1, keepdims=True))
        probs /= probs.sum(axis=-1, keepdims=True)
        steps = probs[0]
        indices = steps.argmax(axis=-1)
        chars, confidence, previous = [], [], None
        for t, idx in enumerate(indices):
            idx = int(idx)
            if idx != self.blank_index and idx != previous and idx < len(self.vocabulary):
                chars.append(self.vocabulary[idx])
                confidence.append(float(steps[t, idx]))
            previous = idx
        text = "".join(chars)
        mean_confidence = sum(confidence) / len(confidence) if confidence else 0.0
        return text, mean_confidence


DEFAULT_WORKERS = 1
DEFAULT_RETRIES = 1  # số lần OCR lại sau lần đầu; tổng số lần OCR/MST = retries + 1


def ocr_captcha(page, mst, shots: Path, ocr, attempt, max_attempts):
    """Chụp ảnh captcha hiện tại và OCR. Trả về chuỗi đoán được, hoặc None nếu thất bại."""
    captcha_path = shots / f"_captcha_{mst}.png"
    try:
        page.locator("img.captchaImg").screenshot(path=str(captcha_path))
        guess, confidence = ocr.recognize(captcha_path)
    except Exception as exc:
        print(f"   [{mst}] OCR lần {attempt}/{max_attempts} lỗi: {exc}")
        return None
    if not guess:
        print(f"   [{mst}] OCR lần {attempt}/{max_attempts} không đọc được ký tự nào.")
        return None
    print(f"[{mst}] OCR lần {attempt}/{max_attempts} dự đoán: {guess} (độ tin cậy TB {confidence:.0%})")
    return guess


def refresh_captcha(page, page_no):
    """Lấy captcha mới (chỉ tải lại trang khi đang ở trang 1)."""
    if page_no == 1:
        page.goto(URL, wait_until="domcontentloaded")
        page.wait_for_selector("#tin")


def submit(page, mst, captcha, page_no):
    page.fill("#tin", mst)
    page.fill("input[name=captcha]", captcha)
    with page.expect_navigation(wait_until="domcontentloaded", timeout=60000):
        if page_no == 1:
            page.click("input.btnCk")
        else:
            page.evaluate(f"goToPage({page_no})")
    page.wait_for_load_state("networkidle")


def fetch_page(page, mst, page_no, shots: Path, ocr, max_attempts, reuse_captcha=None):
    """Trả về (rows, html, status). status: ok | skip

    Phân loại phản hồi: bảng kết quả -> ok | "Không tìm thấy kết quả phù hợp" -> skip |
    "Mã xác nhận không hợp lệ!" hoặc không nhận ra -> OCR lại với captcha mới, tối đa max_attempts
    lần OCR; hết lượt thì skip (MST không được checkpoint, sẽ tra lại ở lần chạy sau).
    """
    captcha = reuse_captcha  # trang 2+ dùng lại captcha đã được web chấp nhận ở trang trước
    attempt = 0
    while True:
        if captcha is None:
            attempt += 1
            captcha = ocr_captcha(page, mst, shots, ocr, attempt, max_attempts)
            if captcha is None:
                if attempt >= max_attempts:
                    print(f"   [{mst}] OCR thất bại {max_attempts} lần -> bỏ qua MST này, sang MST kế tiếp.")
                    return [], "", "skip"
                refresh_captcha(page, page_no)
                continue
        submit(page, mst, captcha, page_no)
        html = page.content()
        kind, rows = classify_response(html)
        if kind == "table":
            return rows, html, "ok"
        if kind == "no_result":
            print(f"   [{mst}] Web báo không tìm thấy kết quả phù hợp -> bỏ qua MST này, sang MST kế tiếp.")
            return [], html, "skip"
        if kind == "captcha_invalid":
            print(f"   [{mst}] Web báo: Mã xác nhận không hợp lệ!")
        else:
            print(f"   [{mst}] Không nhận ra phản hồi của web. Web hiển thị: {visible_hint(html)!r}")
        if attempt >= max_attempts:
            print(f"   [{mst}] Đã thử OCR {max_attempts} lần không thành công -> bỏ qua MST này, sang MST kế tiếp.")
            return [], html, "skip"
        print(f"   [{mst}] Thử OCR lần {attempt + 1}/{max_attempts} với captcha mới...")
        captcha = None
        refresh_captcha(page, page_no)


def lookup(page, mst, shots: Path, ocr, max_attempts):
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_selector("#tin")
    rows, html, status = fetch_page(page, mst, 1, shots, ocr, max_attempts)
    if status == "skip":
        return None
    shot = str(shots / f"{mst}_p1.png")
    page.screenshot(path=shot, full_page=True)
    total = parse_total_pages(html)
    for n in range(2, total + 1):
        more, html_n, st = fetch_page(page, mst, n, shots, ocr, max_attempts,
                                      reuse_captcha=page.input_value("input[name=captcha]") or None)
        if st != "ok":
            print(f"   ! Không lấy được trang {n}")
            break
        rows += more
        page.screenshot(path=str(shots / f"{mst}_p{n}.png"), full_page=True)
    return {"status": "ok", "rows": rows, "shot": shot, "at": datetime.now().strftime("%d/%m/%Y %H:%M")}


def ask_int(prompt, default, minimum):
    """Hỏi người dùng một số nguyên >= minimum; Enter để dùng giá trị mặc định."""
    while True:
        raw = input(f"{prompt} [mặc định {default}]: ").strip()
        if not raw:
            return default
        try:
            value = int(raw)
        except ValueError:
            print("   Vui lòng nhập một số nguyên.")
            continue
        if value < minimum:
            print(f"   Giá trị phải >= {minimum}.")
            continue
        return value


def main():
    ap = argparse.ArgumentParser(description="Tra cứu cưỡng chế nợ thuế từ gdt.gov.vn")
    ap.add_argument("--input", default="sample_import.xlsx")
    ap.add_argument("--sheet", default="CUONG CHE THUE")
    ap.add_argument("--output", default="ket_qua_cuong_che.xlsx")
    ap.add_argument("--shots", default="screenshots")
    ap.add_argument("--progress", default="progress.json")
    ap.add_argument("--limit", type=int, default=0, help="Chỉ tra N MST đầu (để thử)")
    ap.add_argument("--workers", type=int, default=None,
                    help="Số MST tra cứu đồng thời (>= 1). Bỏ trống: hỏi lúc chạy")
    ap.add_argument("--retries", type=int, default=None,
                    help="Số lần OCR lại khi captcha bị từ chối (>= 0; tổng số lần OCR/MST = retries + 1). Bỏ trống: hỏi lúc chạy")
    args = ap.parse_args()
    if args.workers is not None and args.workers < 1:
        ap.error("--workers phải lớn hơn hoặc bằng 1")
    if args.retries is not None and args.retries < 0:
        ap.error("--retries phải lớn hơn hoặc bằng 0")

    # Cấu hình lúc chạy: ưu tiên tham số dòng lệnh; thiếu thì hỏi người dùng (nếu có terminal), không thì dùng mặc định
    interactive = sys.stdin.isatty()
    if args.workers is None:
        args.workers = ask_int("Số worker chạy đồng thời", DEFAULT_WORKERS, 1) if interactive else DEFAULT_WORKERS
    if args.retries is None:
        args.retries = ask_int("Số lần retry OCR khi captcha sai", DEFAULT_RETRIES, 0) if interactive else DEFAULT_RETRIES
    max_attempts = args.retries + 1

    src, dst = Path(args.input), Path(args.output)
    shots = Path(args.shots); shots.mkdir(exist_ok=True)
    prog_path = Path(args.progress)
    progress = json.loads(prog_path.read_text(encoding="utf-8")) if prog_path.exists() else {}

    msts = read_msts(src, args.sheet)
    todo = [m for m in msts if m not in progress]
    if args.limit:
        todo = todo[: args.limit]
    print(f"Tổng {len(msts)} MST, đã xong {len(msts) - len([m for m in msts if m not in progress])}, sẽ tra {len(todo)}.")
    print(f"Cấu hình: {args.workers} worker, retry OCR {args.retries} lần (tối đa {max_attempts} lần OCR/MST).")

    try:
        ocr = CaptchaOCR()
        print("Đã nạp model OCR captcha.")
    except Exception as exc:
        sys.exit(f"Không nạp được model OCR ({exc}). Cài dependencies trong requirements.txt và kiểm tra thư mục model/.")
    progress_lock = threading.Lock()

    def process_one(item):
        # Playwright Sync API/greenlet phải được tạo và dùng trong cùng một luồng.
        from playwright.sync_api import sync_playwright

        index, mst = item
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=False)
                try:
                    ctx = browser.new_context(viewport={"width": 1366, "height": 900}, locale="vi-VN")
                    page = ctx.new_page()
                    print(f"\n({index}/{len(todo)}) MST {mst}")
                    return mst, lookup(page, mst, shots, ocr, max_attempts)
                finally:
                    browser.close()
        except Exception as exc:  # lỗi mạng/timeout: chạy lại ở lần sau
            print(f"[{mst}] Lỗi: {exc}")
            return mst, None

    try:
        indexed = list(enumerate(todo, 1))
        with ThreadPoolExecutor(max_workers=args.workers) as executor:
            futures = [executor.submit(process_one, item) for item in indexed]
            for future in as_completed(futures):
                mst, res = future.result()
                if res is None:
                    print(f"[{mst}] Bỏ qua hoặc lỗi; sẽ được thử lại ở lần chạy sau.")
                    continue
                with progress_lock:
                    progress[mst] = res
                    prog_path.write_text(json.dumps(progress, ensure_ascii=False, indent=1), encoding="utf-8")
                    write_excel(src, args.sheet, dst, msts, progress)
                print(f"[{mst}] -> {len(res['rows'])} quyết định" if res["rows"] else f"[{mst}] -> {NO_DATA_TEXT}")
    except KeyboardInterrupt:
        print("\nĐã dừng. Chạy lại lệnh cũ để tiếp tục từ MST chưa xong.")
    finally:
        write_excel(src, args.sheet, dst, msts, progress)
    print(f"\nĐã ghi: {dst}")


if __name__ == "__main__":
    main()
