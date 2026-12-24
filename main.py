import argparse
import csv
import json
import os
import re
import sys
import time
import uuid
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import load_workbook
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import TimeoutError as PlaywrightTimeout, sync_playwright


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


BASE = Path(__file__).resolve().parent
DEFAULT_INPUT = BASE / "products.xlsx"
DEFAULT_OUTPUT = BASE / "results.csv"
DEFAULT_PROGRESS = BASE / "progress.json"
DEFAULT_REPORT = BASE / "report.csv"
DEFAULT_PROFILE = BASE / "edge_profile"
DEFAULT_EDITOR_URL = "https://shop.tiktok.com/streamer/live/product/set/edit"
RESULT_FIELDS = [
    "time",
    "run_id",
    "index",
    "url",
    "status",
    "reason",
    "before_count",
    "after_count",
]
PRODUCT_COUNT_RE = re.compile(
    r"(\d+)\s*/\s*100\s*(?:sản\s*phẩm(?:\s*trong\s*bộ\s*sản\s*phẩm)?|products?\b)",
    re.IGNORECASE,
)


class AlreadyAddedError(RuntimeError):
    pass


def parse_args():
    parser = argparse.ArgumentParser(
        description="Thêm tuần tự URL sản phẩm vào TikTok LIVE Product Set bằng Microsoft Edge."
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--limit",
        type=int,
        default=3,
        help="Số URL chưa thành công sẽ xử lý (mặc định: 3).",
    )
    mode.add_argument(
        "--all",
        action="store_true",
        help="Xử lý toàn bộ URL còn lại. Chỉ dùng sau khi đã xác nhận chạy toàn bộ.",
    )
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--progress", type=Path, default=DEFAULT_PROGRESS)
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT)
    parser.add_argument("--profile", type=Path, default=DEFAULT_PROFILE)
    parser.add_argument("--editor-url", default=DEFAULT_EDITOR_URL)
    parser.add_argument(
        "--set-name",
        help="Tên chính xác của Product Set cần mở từ danh sách (khuyến nghị).",
    )
    parser.add_argument(
        "--no-prompt",
        action="store_true",
        help="Không chờ Enter nếu trang bộ sản phẩm chưa sẵn sàng.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Chỉ kiểm tra Excel, tiến độ và cấu hình Edge; không mở trình duyệt.",
    )
    parser.add_argument(
        "--retry-failed",
        action="store_true",
        help="Thử lại các URL có trạng thái FAILED; mặc định chỉ xử lý URL PENDING.",
    )
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit phải lớn hơn hoặc bằng 1")
    return args


def now_iso():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def urls_from_excel(path):
    if path.suffix.lower() in {".txt", ".list"}:
        result = []
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            value = line.strip()
            if re.match(r"^https?://", value, re.I):
                result.append(value)
        return list(dict.fromkeys(result))

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        result = []
        for row in workbook.active.iter_rows(values_only=True):
            for cell in row:
                if isinstance(cell, str) and re.match(r"^https?://", cell.strip(), re.I):
                    result.append(cell.strip())
                    break
        return list(dict.fromkeys(result))
    finally:
        workbook.close()


def validate_product_url(url):
    try:
        parsed = urlparse(url)
    except ValueError:
        return False, "URL không phân tích được"
    host = (parsed.hostname or "").lower()
    if parsed.scheme not in {"http", "https"} or not host:
        return False, "URL phải dùng http/https và có tên miền"
    if host != "tiktok.com" and not host.endswith(".tiktok.com"):
        return False, "URL không thuộc tên miền TikTok"
    if host == "vt.tiktok.com":
        return True, ""
    product_paths = ("/product/", "/pdp/")
    if not any(marker in parsed.path.lower() for marker in product_paths):
        return False, "URL không có đường dẫn sản phẩm TikTok (/product/ hoặc /pdp/)"
    return True, ""


def resolve_product_url(context, url):
    """Mở rộng liên kết rút gọn TikTok trước khi nhập vào Product Set."""
    parsed = urlparse(url)
    if (parsed.hostname or "").lower() != "vt.tiktok.com":
        return url

    try:
        response = context.request.get(url, timeout=20_000, max_redirects=10)
        resolved_url = response.url
    except PlaywrightError as exc:
        raise RuntimeError(f"Không mở rộng được URL rút gọn TikTok: {exc}") from exc

    valid, reason = validate_product_url(resolved_url)
    if not valid or (urlparse(resolved_url).hostname or "").lower() == "vt.tiktok.com":
        detail = reason or "liên kết không chuyển tới URL sản phẩm TikTok"
        raise RuntimeError(f"URL rút gọn không hợp lệ: {detail}")

    product_id_match = re.search(r"/(?:pdp|product)/(\d+)", urlparse(resolved_url).path, re.I)
    if product_id_match is None:
        raise RuntimeError("URL rút gọn không chứa mã sản phẩm TikTok")
    return f"https://shop.tiktok.com/vn/pdp/{product_id_match.group(1)}"


BROWSERS = {
    "Edge": ("Microsoft Edge", "Microsoft", "Edge", "msedge.exe"),
    "Chrome": ("Google Chrome", "Google", "Chrome", "chrome.exe"),
}


def browser_executable(browser):
    name, vendor, product, executable = BROWSERS[browser]
    candidates = []
    for key in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        root = os.environ.get(key)
        if root:
            candidates.append(Path(root) / vendor / product / "Application" / executable)
    for candidate in dict.fromkeys(candidates):
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(
        f"Không tìm thấy {name}. Hãy cài {name} hoặc chọn trình duyệt khác."
    )


def edge_executable():
    return browser_executable("Edge")


def read_results(path):
    if not path.exists() or path.stat().st_size == 0:
        return []
    try:
        with path.open(encoding="utf-8-sig", newline="") as handle:
            return list(csv.DictReader(handle))
    except (OSError, csv.Error) as exc:
        raise RuntimeError(f"Không đọc được tiến độ {path}: {exc}") from exc


def append_result(path, row):
    path.parent.mkdir(parents=True, exist_ok=True)
    needs_header = not path.exists() or path.stat().st_size == 0
    with path.open("a", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=RESULT_FIELDS)
        if needs_header:
            writer.writeheader()
        writer.writerow({field: row.get(field, "") for field in RESULT_FIELDS})
        handle.flush()
        os.fsync(handle.fileno())


def latest_by_url(rows):
    return {row.get("url", ""): row for row in rows if row.get("url")}


def write_json_atomic(path, payload):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


def save_progress(path, urls, result_path, run_id, running=False):
    rows = read_results(result_path)
    latest = latest_by_url(rows)
    successes = [url for url in urls if latest.get(url, {}).get("status") == "SUCCESS"]
    failures = [url for url in urls if latest.get(url, {}).get("status") == "FAILED"]
    pending = [url for url in urls if url not in latest]
    write_json_atomic(
        path,
        {
            "updated_at": now_iso(),
            "run_id": run_id,
            "running": running,
            "total": len(urls),
            "success": len(successes),
            "failed_latest": len(failures),
            "remaining": len(pending),
            "successful_urls": successes,
            "failed_urls": failures,
        },
    )


def export_report(path, urls, result_path):
    rows = read_results(result_path)
    latest = latest_by_url(rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        fields = ["index", "url", "status", "time", "reason", "before_count", "after_count"]
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        for index, url in enumerate(urls, 1):
            row = latest.get(url, {})
            writer.writerow(
                {
                    "index": index,
                    "url": url,
                    "status": row.get("status", "PENDING"),
                    "time": row.get("time", ""),
                    "reason": row.get("reason", ""),
                    "before_count": row.get("before_count", ""),
                    "after_count": row.get("after_count", ""),
                }
            )


def is_page_alive(page):
    try:
        return page is not None and not page.is_closed()
    except PlaywrightError:
        return False


def product_set_score(page):
    if not is_page_alive(page):
        return -1
    try:
        url = page.url.lower()
    except PlaywrightError:
        return -1
    score = 0
    if "tiktok.com" in url:
        score += 1
    if "/live/product/set" in url:
        score += 4
    if "/edit" in url:
        score += 2
    return score


def find_product_set_page(context, preferred=None):
    if is_page_alive(preferred) and product_set_score(preferred) >= 5:
        return preferred
    pages = [page for page in context.pages if is_page_alive(page)]
    if not pages:
        return context.new_page()
    return max(pages, key=product_set_score)


def first_visible(locator):
    for index in range(locator.count()):
        candidate = locator.nth(index)
        try:
            if candidate.is_visible():
                return candidate
        except PlaywrightError:
            continue
    return None


def visible_dialog(page):
    return first_visible(page.locator('[role="dialog"], .arco-drawer-inner'))


def count_products(page):
    if not is_page_alive(page):
        raise RuntimeError("Tab TikTok đã bị đóng")
    body = page.locator("body").inner_text(timeout=10_000)
    match = PRODUCT_COUNT_RE.search(body)
    return int(match.group(1)) if match else None


def wait_for_count(page, previous=None, timeout_ms=20_000):
    deadline = time.monotonic() + timeout_ms / 1000
    last = None
    while time.monotonic() < deadline:
        try:
            last = count_products(page)
            if last is not None and (previous is None or last > previous):
                return last
        except (PlaywrightError, RuntimeError) as exc:
            if not is_page_alive(page):
                raise RuntimeError("Tab TikTok đã bị đóng trong khi chờ kết quả") from exc
        # Do not wait through the Page object here: Edge can close the tab between
        # is_page_alive() and wait_for_timeout(), which would leak TargetClosedError.
        time.sleep(0.4)
    return last


def recover_modal(page):
    if not is_page_alive(page):
        return
    try:
        dialog = visible_dialog(page)
        if dialog is None:
            return
        cancel = first_visible(
            dialog.get_by_role("button", name=re.compile(r"^(Hủy|Cancel)$", re.I))
        )
        if cancel is not None:
            cancel.click(timeout=3_000)
        else:
            page.keyboard.press("Escape")
        page.wait_for_timeout(500)
    except PlaywrightError:
        return


def click_url_mode(dialog):
    pattern = re.compile(r"^(URL\s*sản\s*phẩm|Product\s+URL)$", re.I)
    for locator in (
        dialog.get_by_role("tab", name=pattern),
        dialog.get_by_role("button", name=pattern),
        dialog.get_by_text(pattern, exact=True),
    ):
        candidate = first_visible(locator)
        if candidate is not None:
            candidate.click(timeout=10_000)
            return
    raise RuntimeError("Không tìm thấy mục 'URL sản phẩm' trong hộp thoại")


def choose_first_product(dialog):
    checkboxes = dialog.get_by_role("checkbox")
    for index in range(checkboxes.count() - 1, -1, -1):
        checkbox = checkboxes.nth(index)
        try:
            if checkbox.is_visible() and checkbox.is_enabled() and not checkbox.is_checked():
                checkbox.click(timeout=5_000)
                return True
        except PlaywrightError:
            continue
    return False


def add_one(page, url):
    add_button = first_visible(
        page.get_by_role(
            "button", name=re.compile(r"^(Thêm\s+sản\s+phẩm|Add\s+products)$", re.I)
        )
    )
    if add_button is None:
        raise RuntimeError("Không tìm thấy nút 'Thêm sản phẩm' trên trang bộ sản phẩm")
    add_button.click(timeout=12_000)

    dialog = None
    deadline = time.monotonic() + 12
    while time.monotonic() < deadline and dialog is None:
        dialog = visible_dialog(page)
        if dialog is None:
            page.wait_for_timeout(250)
    if dialog is None:
        raise RuntimeError("Hộp thoại thêm sản phẩm không xuất hiện")

    click_url_mode(dialog)
    field = first_visible(
        dialog.locator(
            'input[placeholder*="URL" i], textarea[placeholder*="URL" i], input[type="url"]'
        )
    )
    if field is None:
        raise RuntimeError("Không tìm thấy ô nhập URL sản phẩm")
    field.fill(url, timeout=10_000)

    import_button = first_visible(
        dialog.get_by_role(
            "button",
            name=re.compile(r"^(URL\s*sản\s*phẩm|Product\s+URLs)$", re.I),
        )
    )
    search_button = first_visible(
        dialog.get_by_role(
            "button",
            name=re.compile(r"^(Tìm|Tìm kiếm|Tra cứu|Kiểm tra|Search)$", re.I),
        )
    )
    if import_button is not None:
        import_button.click(timeout=10_000)
    elif search_button is not None:
        search_button.click(timeout=10_000)
    else:
        field.press("Enter")

    confirm_pattern = re.compile(
        r"^(Thêm\s+sản\s+phẩm|Add\s+products)(?:\s*\(.*\))?$", re.I
    )
    confirm = None
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        confirm = first_visible(dialog.get_by_role("button", name=confirm_pattern))
        if confirm is not None and confirm.is_enabled():
            break
        choose_first_product(dialog)
        page.wait_for_timeout(400)
    if confirm is None or not confirm.is_enabled():
        already_added = first_visible(
            dialog.get_by_text(re.compile(r"^(Added|Đã\s+thêm)$", re.I), exact=True)
        )
        if already_added is not None:
            raise AlreadyAddedError("Sản phẩm đã có sẵn trong Product Set; không thêm lại")
        message = re.sub(r"\s+", " ", dialog.inner_text(timeout=5_000)).strip()
        raise RuntimeError(
            "Không tìm thấy sản phẩm hợp lệ hoặc nút thêm vẫn bị vô hiệu hóa"
            + (f": {message[:220]}" if message else "")
        )

    confirm.click(timeout=10_000)
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        if visible_dialog(page) is None:
            return
        page.wait_for_timeout(300)
    raise RuntimeError("Hộp thoại không đóng sau khi xác nhận thêm sản phẩm")


def open_product_set_editor(page, set_name, timeout_ms=20_000):
    title = None
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        title = first_visible(page.get_by_text(set_name, exact=True))
        if title is not None:
            break
        time.sleep(0.4)
    if title is None:
        raise RuntimeError(f"Không tìm thấy Product Set có tên chính xác: {set_name}")
    card = title.locator("xpath=../../../..")
    edit_icon = first_visible(card.locator("svg.alliance-icon-Edit_Metrics"))
    if edit_icon is None:
        raise RuntimeError(f"Không tìm thấy nút sửa của Product Set: {set_name}")
    edit_icon.click(timeout=10_000)
    try:
        page.wait_for_url(re.compile(r"/live/product/set/edit(?:\?|$)"), timeout=15_000)
    except PlaywrightTimeout:
        pass
    if wait_for_count(page, timeout_ms=15_000) is None:
        raise RuntimeError(f"Đã mở {set_name} nhưng không đọc được bộ đếm N/100")
    name_field = first_visible(
        page.locator(
            'input[placeholder*="name for the product set" i], '
            'input[placeholder*="tên bộ sản phẩm" i]'
        )
    )
    if name_field is not None and name_field.input_value().strip() != set_name:
        raise RuntimeError("Tên Product Set trong biểu mẫu không khớp với lựa chọn")
    return page


def current_product_set_name(page):
    name_field = first_visible(
        page.locator(
            'input[placeholder*="name for the product set" i], '
            'input[placeholder*="tên bộ sản phẩm" i]'
        )
    )
    if name_field is None:
        raise RuntimeError("Không đọc được tên Product Set trong biểu mẫu chỉnh sửa")
    value = name_field.input_value().strip()
    if not value:
        raise RuntimeError("Tên Product Set trong biểu mẫu đang trống")
    return value


def reopen_product_set_editor(page, set_name):
    page.goto(
        "https://shop.tiktok.com/streamer/live/product/set",
        wait_until="domcontentloaded",
        timeout=60_000,
    )
    return open_product_set_editor(page, set_name)


def recover_product_set_editor(page, set_name):
    """Close an add-product drawer and keep using the current editor when possible."""
    recover_modal(page)
    if is_page_alive(page):
        try:
            current_count = wait_for_count(page, timeout_ms=5_000)
            if current_count is not None and current_product_set_name(page) == set_name:
                return page
        except (PlaywrightError, RuntimeError):
            pass
    return reopen_product_set_editor(page, set_name)


def submit_and_verify(page, set_name, expected_count):
    submit = first_visible(
        page.get_by_role(
            "button", name=re.compile(r"^(Submit|Lưu|Gửi)$", re.IGNORECASE)
        )
    )
    if submit is None or not submit.is_enabled():
        raise RuntimeError("Không tìm thấy nút Submit đang hoạt động để lưu Product Set")
    submit.click(timeout=12_000)
    page.wait_for_timeout(2_000)

    if not is_page_alive(page):
        raise RuntimeError("Tab TikTok đóng trong khi lưu Product Set")
    if "/live/product/set/edit" in page.url.lower():
        page = reopen_product_set_editor(page, set_name)
    else:
        try:
            page.wait_for_load_state("domcontentloaded", timeout=15_000)
        except PlaywrightTimeout:
            pass
        page = open_product_set_editor(page, set_name)
    persisted = count_products(page)
    if persisted is None or persisted < expected_count:
        raise RuntimeError(
            f"Submit xong nhưng bộ đếm lưu trên máy chủ là {persisted}, "
            f"thấp hơn mức cần xác nhận {expected_count}"
        )
    return page, persisted


def wait_until_editor_ready(context, page, editor_url, set_name, allow_prompt):
    page = find_product_set_page(context, page)
    if product_set_score(page) < 5:
        try:
            page.goto(editor_url, wait_until="domcontentloaded", timeout=60_000)
        except PlaywrightTimeout:
            print("Trang TikTok tải chậm; tiếp tục kiểm tra tab hiện tại.")
    page.bring_to_front()
    if wait_for_count(page, timeout_ms=15_000) is not None:
        if not set_name or current_product_set_name(page) == set_name:
            return page
        return reopen_product_set_editor(page, set_name)
    if set_name:
        return open_product_set_editor(page, set_name)
    if not allow_prompt:
        raise RuntimeError(
            "Chưa ở trang chỉnh sửa TikTok LIVE Product Set. Hãy dùng --set-name."
        )
    print(
        "Hãy đăng nhập (nếu cần), mở đúng trang CHỈNH SỬA TikTok LIVE Product Set "
        "có bộ đếm N/100, rồi quay lại Terminal và nhấn Enter."
    )
    input("Nhấn Enter khi trang đã sẵn sàng...")
    page = find_product_set_page(context, page)
    page.bring_to_front()
    if wait_for_count(page, timeout_ms=15_000) is None:
        raise RuntimeError("Không đọc được bộ đếm N/100 trên trang chỉnh sửa")
    return page


def launch_browser(playwright, profile, browser):
    executable = browser_executable(browser)
    profile.mkdir(parents=True, exist_ok=True)
    print(f"{browser}: {executable}")
    print(f"Hồ sơ {browser}: {profile.resolve()}")
    try:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(profile.resolve()),
            executable_path=str(executable),
            headless=False,
            no_viewport=True,
            args=["--start-maximized"],
        )
    except PlaywrightError as exc:
        message = str(exc)
        if "ProcessSingleton" in message or "user data directory" in message.lower():
            raise RuntimeError(
                f"Hồ sơ {browser} đang được sử dụng. Hãy đóng cửa sổ {browser} "
                "do ứng dụng mở rồi chạy lại."
            ) from exc
        raise RuntimeError(f"Không mở được {browser}: {message}") from exc
    return context


def launch_edge(playwright, profile):
    return launch_browser(playwright, profile, "Edge")


def record_result(args, urls, run_id, index, url, status, reason, before, after):
    append_result(
        args.output,
        {
            "time": now_iso(),
            "run_id": run_id,
            "index": index,
            "url": url,
            "status": status,
            "reason": reason,
            "before_count": "" if before is None else before,
            "after_count": "" if after is None else after,
        },
    )
    save_progress(args.progress, urls, args.output, run_id, running=True)
    export_report(args.report, urls, args.output)


def run(args, *, urls=None, stop=None, on_progress=None):
    if not args.input.exists():
        raise FileNotFoundError(
            f"Chưa có {args.input}. Tạo file Excel, mỗi dòng một URL sản phẩm."
        )
    if urls is None:
        urls = urls_from_excel(args.input)
    if not urls:
        raise RuntimeError("Không tìm thấy URL nào trong Excel")

    rows = read_results(args.output)
    latest = latest_by_url(rows)
    done = {
        url for url in urls if latest.get(url, {}).get("status", "").upper() == "SUCCESS"
    }
    if args.retry_failed:
        pending = [url for url in urls if url not in done]
    else:
        pending = [url for url in urls if url not in latest]
    limit = len(pending) if args.all else min(args.limit, len(pending))
    selected = pending[:limit]
    run_id = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]

    print(
        f"Tổng URL duy nhất: {len(urls)} | Đã thành công: {len(done)} | "
        f"Còn lại: {len(pending)} | Lần này: {len(selected)}"
    )
    print("Chế độ:", "TOÀN BỘ" if args.all else f"THỬ {limit} URL")
    browser = getattr(args, "browser", "Edge")
    print(f"Trình duyệt: {browser_executable(browser)}")
    if args.dry_run or not selected:
        save_progress(args.progress, urls, args.output, run_id, running=False)
        export_report(args.report, urls, args.output)
        return 0

    save_progress(args.progress, urls, args.output, run_id, running=True)
    context = None
    stop_reason = ""
    try:
        with sync_playwright() as playwright:
            context = launch_browser(playwright, args.profile, browser)
            page = context.pages[0] if context.pages else context.new_page()
            page = wait_until_editor_ready(
                context,
                page,
                args.editor_url,
                args.set_name,
                allow_prompt=not args.no_prompt,
            )
            active_set_name = current_product_set_name(page)
            if args.set_name and active_set_name != args.set_name:
                raise RuntimeError("Tên bộ sản phẩm không khớp.")
            print(f"Đã kết nối tab: {page.url} | Product Set: {active_set_name}")

            for sequence, url in enumerate(selected, 1):
                if stop and stop.is_set():
                    stop_reason = "Đã dừng theo yêu cầu"
                    break
                index = urls.index(url) + 1
                valid, validation_reason = validate_product_url(url)
                if not valid:
                    record_result(
                        args,
                        urls,
                        run_id,
                        index,
                        url,
                        "FAILED",
                        validation_reason,
                        None,
                        None,
                    )
                    print(f"[{sequence}/{len(selected)}] FAILED: {url} | {validation_reason}")
                    if on_progress:
                        on_progress(sequence, len(selected), url, "FAILED", validation_reason)
                    continue

                page = find_product_set_page(context, page)
                if not is_page_alive(page):
                    stop_reason = "Không còn tab TikTok đang mở"
                    break
                before = count_products(page)
                if before is None:
                    stop_reason = "Không đọc được bộ đếm sản phẩm; dừng để tránh thêm nhầm"
                    break
                if before >= 100:
                    stop_reason = "Bộ sản phẩm đã đủ 100 sản phẩm"
                    break

                status = "FAILED"
                reason = ""
                after = before
                try:
                    product_url = resolve_product_url(context, url)
                    if product_url != url:
                        print(f"[{sequence}/{len(selected)}] URL chuẩn: {product_url}")
                    recover_modal(page)
                    add_one(page, product_url)
                    draft_count = wait_for_count(page, previous=before, timeout_ms=20_000)
                    if draft_count is not None and draft_count > before:
                        page, after = submit_and_verify(
                            page, active_set_name, expected_count=before + 1
                        )
                        status = "SUCCESS"
                    else:
                        after = draft_count
                        reason = (
                            "Đã gửi thao tác nhưng không xác nhận được bộ đếm tăng; "
                            "không tự thử lại để tránh thêm trùng"
                        )
                except AlreadyAddedError as exc:
                    status = "SUCCESS"
                    reason = str(exc)
                    after = before
                    recover_modal(page)
                except (PlaywrightError, RuntimeError) as exc:
                    reason = re.sub(r"\s+", " ", str(exc)).strip()[:500]
                    try:
                        if not is_page_alive(page):
                            page = find_product_set_page(context)
                        if not is_page_alive(page):
                            raise RuntimeError(f"Không còn tab {browser} đang hoạt động")
                        page = recover_product_set_editor(page, active_set_name)
                    except (PlaywrightError, RuntimeError) as recovery_exc:
                        stop_reason = (
                            "Không thể khôi phục editor sau lỗi: "
                            + re.sub(r"\s+", " ", str(recovery_exc)).strip()[:300]
                        )

                record_result(
                    args,
                    urls,
                    run_id,
                    index,
                    url,
                    status,
                    reason,
                    before,
                    after,
                )
                suffix = f" | {reason}" if reason else ""
                print(f"[{sequence}/{len(selected)}] {status}: {url}{suffix}")
                if on_progress:
                    on_progress(sequence, len(selected), url, status, reason)
                if stop_reason:
                    break
                page.wait_for_timeout(1_000)
    finally:
        if context is not None:
            try:
                context.close()
            except PlaywrightError:
                pass
        save_progress(args.progress, urls, args.output, run_id, running=False)
        export_report(args.report, urls, args.output)

    if stop_reason:
        print(f"DỪNG: {stop_reason}")
        if on_progress:
            raise RuntimeError(stop_reason)
    rows = read_results(args.output)
    latest = latest_by_url(rows)
    successes = [url for url in urls if latest.get(url, {}).get("status") == "SUCCESS"]
    failures = [url for url in urls if latest.get(url, {}).get("status") == "FAILED"]
    pending_count = sum(1 for url in urls if url not in latest)
    print(
        f"KẾT QUẢ: {len(successes)}/{len(urls)} thành công; "
        f"{len(failures)} thất bại gần nhất; {pending_count} chưa xử lý."
    )
    print(f"Nhật ký: {args.output.resolve()}")
    print(f"Checkpoint: {args.progress.resolve()}")
    print(f"Báo cáo: {args.report.resolve()}")
    return 2 if stop_reason else 0


def main():
    try:
        return run(parse_args())
    except KeyboardInterrupt:
        print("Đã dừng theo yêu cầu. Tiến độ đã ghi đến URL hoàn tất gần nhất.")
        return 130
    except Exception as exc:
        print(f"LỖI: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
