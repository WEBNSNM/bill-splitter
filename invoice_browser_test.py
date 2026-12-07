"""Exercise a deployed invoice test page through its public browser UI."""

import argparse
import base64
import json
import re
import sys
import time
from pathlib import Path
from urllib.parse import urlsplit

from bill_splitter.invoice_batch import VerificationPaused


def endpoint(url):
    """接口只按路径匹配：域名、端口和查询参数在不同地区可能不同，忽略它们。
    配置里可以只写路径（以 / 开头），也可以写完整地址。"""
    path = urlsplit(url).path if "://" in url else url.split("?", 1)[0].split("#", 1)[0]
    if not path.startswith("/"):
        raise ValueError(f"接口地址须为以 / 开头的路径或完整地址：{url}")
    return path.rstrip("/") or "/"


def pointer(document, path):
    if path == "":
        return document
    if not path.startswith("/"):
        raise ValueError("响应字段路径须使用 JSON Pointer，例如 /code")
    for segment in path[1:].split("/"):
        key = segment.replace("~1", "/").replace("~0", "~")
        document = document[int(key)] if isinstance(document, list) else document[key]
    return document


def click(page, selector, name):
    target = page.locator(selector) if selector else page.get_by_role("button", name=name, exact=True)
    target.click()


def click_and_check(page, settings, expected_endpoint, *, manual_timeout=None, requests_log=None):
    def matches(response):
        return response.request.method == settings.get("method", "POST").upper() and (
            endpoint(response.url) == expected_endpoint
        )

    start = len(requests_log) if requests_log is not None else 0
    # 接口响应单独设置等待时间：查验接口在服务端较慢，页面级默认 15 秒不够
    timeout = manual_timeout if manual_timeout is not None else settings.get("timeout_ms", 60000)
    began = time.monotonic()
    responses, failures = [], []

    def on_response(response):
        if matches(response):
            responses.append(response)

    def on_failed(request):
        if request.method == settings.get("method", "POST").upper() and endpoint(request.url) == expected_endpoint:
            failures.append(request.failure)

    page.on("response", on_response)
    page.on("requestfailed", on_failed)
    try:
        if manual_timeout is None:
            click(page, settings.get("selector"), settings["button"])
        else:
            page.bring_to_front()
        # 收到响应或请求失败都立即结束等待，不必耗满超时时间
        while not responses and not failures and (time.monotonic() - began) * 1000 < timeout:
            page.wait_for_timeout(200)
    finally:
        page.remove_listener("response", on_response)
        page.remove_listener("requestfailed", on_failed)
    if responses:
        return check_response(responses[0], settings)
    # 说明期间页面实际的请求情况，便于判断是没点到、地址不一致、请求失败还是服务端太慢
    sent = (requests_log or [])[start:][-10:]
    target = settings.get("selector") or f'按钮「{settings["button"]}」'
    elapsed = time.monotonic() - began
    if failures:
        raise ValueError(f"点击 {target} 后 {expected_endpoint} 请求失败（{failures[0]}），"
                         f"用时 {elapsed:.0f} 秒。期间页面的请求：{sent}")
    raise ValueError(
        f"点击 {target} 后等待 {elapsed:.0f} 秒未收到 {expected_endpoint} 的响应。"
        f"期间页面的请求：{sent or '无'}"
    )


class CaptchaRejected(ValueError):
    pass


def check_response(response, settings):
    if not response.ok:
        if response.status == 429:
            raise VerificationPaused("网站提示请求过于频繁")
        raise ValueError(f"接口返回 HTTP {response.status}")
    if "success_field" in settings:
        actual = pointer(response.json(), settings["success_field"])
        expected = settings["success_value"]
        if type(actual) is not type(expected) or actual != expected:
            if isinstance(actual, str) and any(word in actual for word in ("频繁", "次数上限", "超过查验次数", "次数已达")):
                raise VerificationPaused(actual)
            if isinstance(actual, str) and "验证码" in actual and any(
                word in actual for word in ("错误", "不正确", "过期", "失效", "不一致", "有误")
            ):
                raise CaptchaRejected(actual)
            raise ValueError(f"响应中的业务状态与预期不符：{response.text()[:500]}")
    return response


def read_page_text(page, selector):
    element = page.locator(selector).first
    element.wait_for(state="visible")
    return element.evaluate("(node) => (node.value ?? node.innerText ?? node.textContent ?? '').trim()")


def captcha_rule(prompt):
    colors = [color for color in ("红色", "蓝色") if color in prompt]
    return colors[0] if len(colors) == 1 else "全文" if not colors and "验证码" in prompt else "未知"


def read_captcha(page, settings):
    """读取验证码提示与图片，图片交给人工识别。返回 (提示, 规则, PNG/GIF 字节, src)。"""
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

    image = page.locator(settings["captcha_image_selector"]).first
    try:
        image.wait_for(state="visible")
    except PlaywrightTimeoutError as error:
        raise TimeoutError("等待税务网站显示验证码图片超时。") from error
    if settings.get("captcha_data_uri", True):
        try:
            image.evaluate("(node) => new Promise((resolve, reject) => {"
                           "const start = Date.now();"
                           "(function check() {"
                           "  if ((node.getAttribute('src') || '').startsWith('data:image')) resolve();"
                           "  else if (Date.now() - start > 15000) reject(new Error('timeout'));"
                           "  else setTimeout(check, 100);"
                           "})(); })")
        except Exception:
            pass
    src = image.get_attribute("src") or ""
    match = re.match(r"data:image/(?:png|gif);base64,(.+)$", src, re.S)
    data = base64.b64decode(match[1]) if match else image.screenshot(type="png")
    prompt = ""
    if settings.get("captcha_prompt_selector"):
        hint = page.locator(settings["captcha_prompt_selector"]).first
        try:
            hint.wait_for(state="visible", timeout=3000)
            prompt = hint.inner_text().strip()
        except PlaywrightTimeoutError:
            prompt = "网页未显示验证码提示，请核对 Edge 页面或换一张"
            return prompt, "未知", data, src
    return prompt, captcha_rule(prompt), data, src


def refresh_captcha(page, settings, old_src):
    image = page.locator(settings["captcha_image_selector"]).first
    image.click()
    try:
        image.evaluate("(node, old) => new Promise((resolve, reject) => {"
                       "const start = Date.now();"
                       "(function check() {"
                       "  if (node.getAttribute('src') !== old) resolve();"
                       "  else if (Date.now() - start > 10000) reject(new Error('timeout'));"
                       "  else setTimeout(check, 100);"
                       "})(); })", old_src)
    except Exception:
        page.wait_for_timeout(500)


def _jpeg_info(data):
    if data[:2] != b"\xff\xd8":
        raise ValueError("截图不是 JPEG 格式")
    index = 2
    while index + 4 <= len(data):
        if data[index] != 0xFF:
            raise ValueError("JPEG 数据损坏")
        marker = data[index + 1]
        if marker == 0xFF:
            index += 1
            continue
        length = int.from_bytes(data[index + 2:index + 4], "big")
        if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
            height = int.from_bytes(data[index + 5:index + 7], "big")
            width = int.from_bytes(data[index + 7:index + 9], "big")
            return width, height, data[index + 9]
        index += 2 + length
    raise ValueError("JPEG 缺少尺寸信息")


def jpeg_to_pdf(data):
    """把一张 JPEG 包装成单页 PDF，页宽按 A4 宽度等比缩放。"""
    width, height, components = _jpeg_info(data)
    space = {1: "/DeviceGray", 3: "/DeviceRGB", 4: "/DeviceCMYK"}.get(components)
    if not space:
        raise ValueError("不支持的 JPEG 颜色通道")
    page_width = 595.28
    page_height = page_width * height / width
    content = f"q {page_width:.2f} 0 0 {page_height:.2f} 0 0 cm /Im0 Do Q".encode()
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_width:.2f} {page_height:.2f}] "
         "/Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>").encode(),
        (f"<< /Type /XObject /Subtype /Image /Width {width} /Height {height} /ColorSpace {space} "
         f"/BitsPerComponent 8 /Filter /DCTDecode /Length {len(data)} >>\nstream\n").encode()
        + data + b"\nendstream",
        f"<< /Length {len(content)} >>\nstream\n".encode() + content + b"\nendstream",
    ]
    output = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for number, body in enumerate(objects, 1):
        offsets.append(len(output))
        output += f"{number} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(output)
    output += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
    output += b"".join(f"{offset:010d} 00000 n \n".encode() for offset in offsets)
    output += f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    return bytes(output)


# 拦截页面的 window.print：不弹系统打印框，只记录打印请求，由程序直接输出 PDF
PRINT_HOOK = "window.print = () => { window.__invoicePrint = (window.__invoicePrint || 0) + 1; };"


def print_to_pdf(page, settings):
    """点击页面打印按钮（如已配置），用浏览器打印引擎生成 PDF，保留文字层和打印样式。"""
    target = page
    if settings.get("print_button") or settings.get("print_button_selector"):
        before = set(page.context.pages)
        click(page, settings.get("print_button_selector"), settings.get("print_button", "打印"))
        deadline = settings.get("timeout_ms", 15000)
        waited = 0
        while True:
            requested = [p for p in page.context.pages if p.evaluate("window.__invoicePrint || 0")]
            if requested:
                target = requested[-1]
                break
            if waited >= deadline:
                opened = [p for p in page.context.pages if p not in before]
                if not opened:
                    raise ValueError("点击打印后页面未发起打印")
                target = opened[-1]
                break
            page.wait_for_timeout(100)
            waited += 100
        target.wait_for_load_state()
    session = page.context.new_cdp_session(target)
    try:
        result = session.send("Page.printToPDF", {"printBackground": True, "preferCSSPageSize": True})
    finally:
        session.detach()
    return base64.b64decode(result["data"])


# 把发票详情区域复制到页面最外层单独打印：保留原有 class 和 data-v 属性以沿用页面样式，
# canvas（二维码）转成图片，打印时隐藏其他内容和「打印」按钮。
ISOLATE_ELEMENT = r"""async ([selector, hide, timeout, expected]) => {
  const source = document.querySelector(selector);
  if (!source) throw new Error('找不到发票详情区域 ' + selector);
  document.getElementById('__invoice_print_root')?.remove();
  document.getElementById('__invoice_print_style')?.remove();
  const wrapper = document.createElement('div');
  wrapper.id = '__invoice_print_root';
  // 复制弹窗内部祖先的 class 和 data-v 属性，使页面样式继续生效；
  // 弹窗外框（t-dialog*）不复制，否则会多出边框、圆角和固定宽度
  let holder = wrapper, chain = [];
  for (let node = source.parentElement; node && node !== document.body; node = node.parentElement) {
    if ([...node.classList].some((name) => name.startsWith('t-dialog'))) break;
    chain.unshift(node);
  }
  for (const node of chain.slice(-3)) {
    const shell = document.createElement('div');
    for (const attr of node.attributes) if (attr.name === 'class' || attr.name.startsWith('data-v')) shell.setAttribute(attr.name, attr.value);
    holder.appendChild(shell); holder = shell;
  }
  const detailSelector = '.t-table__content';
  const sections = [...source.querySelectorAll(detailSelector)];
  const isComplete = () => {
    if (!expected.length) return false;
    const names = [...source.querySelectorAll('.t-table__content tbody tr td:first-child')]
      .map(cell => cell.textContent.normalize('NFKC').replace(/\s+/g, ''))
      .filter(Boolean);
    return names.length === expected.length && names.every((name, index) => name === expected[index]);
  };
  let complete = isComplete();
  let clone;
  const expandable = sections.filter(node => node.style.getPropertyValue('height'));
  if (expected.length && !complete && expandable.length) {
    const heights = expandable.map(node => [
      node, node.style.getPropertyValue('height'), node.style.getPropertyPriority('height'),
    ]);
    try {
      for (const [node] of heights) node.style.removeProperty('height');
      const deadline = performance.now() + Math.min(timeout, 2000);
      do {
        await new Promise(resolve => setTimeout(resolve, 50));
        complete = isComplete();
      } while (!complete && performance.now() < deadline);
      if (complete) clone = source.cloneNode(true);
    } finally {
      for (const [node, height, priority] of heights) {
        node.style.setProperty('height', height, priority);
      }
    }
  }
  clone ??= source.cloneNode(true);
  const copies = clone.querySelectorAll(detailSelector);
  const afterScroll = () => new Promise(resolve =>
    requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(resolve))));
  const scrollSections = complete ? [] : [...source.querySelectorAll(detailSelector)];
  for (const [index, content] of scrollSections.entries()) {
    const body = content.querySelector('table > tbody');
    if (!body || content.scrollHeight <= content.clientHeight + 1) continue;
    // A normal table already occupies the full scroll area. A virtual table
    // renders a shorter window and reserves the remaining space separately.
    if (body.closest('table').getBoundingClientRect().height >= content.scrollHeight - 2) continue;
    const previousTop = content.scrollTop;
    const initialRowCount = body.rows.length;
    const rows = [];
    const rowKeys = [];
    const scrollTo = async (top) => {
      top = Math.max(0, Math.min(top, content.scrollHeight - content.clientHeight));
      if (Math.abs(top - content.scrollTop) < 1) return;
      await new Promise((resolve, reject) => {
        const observer = new MutationObserver(() => {
          clearTimeout(timer);
          observer.disconnect();
          resolve();
        });
        observer.observe(content, {subtree: true, childList: true, characterData: true,
          attributes: true, attributeFilter: ['data-index', 'data-rowindex', 'data-row-key', 'data-rowkey']});
        const timer = setTimeout(() => {
          observer.disconnect();
          reject(new Error('滚动后商品明细未更新，无法确认打印内容完整。'));
        }, timeout);
        content.scrollTop = top;
      });
      await afterScroll();
    };
    try {
      await scrollTo(0);
      const step = Math.max(1, Math.floor(content.clientHeight / 2));
      while (true) {
        const visible = [...content.querySelectorAll('table > tbody > tr')]
          .filter(row => row.cells.length && row.textContent.trim());
        const keys = visible.map(row => row.getAttribute('data-index')
          ?? row.getAttribute('data-rowindex') ?? row.getAttribute('data-row-key')
          ?? row.getAttribute('data-rowkey') ?? row.textContent);
        let overlap = Math.min(rowKeys.length, keys.length);
        while (overlap && !keys.slice(0, overlap).every(
          (key, offset) => key === rowKeys[rowKeys.length - overlap + offset])) overlap--;
        if (rows.length && visible.length && !overlap) {
          throw new Error('商品明细滚动时缺少重叠行，无法确认打印内容完整。');
        }
        for (let offset = overlap; offset < visible.length; offset++) {
          const row = visible[offset].cloneNode(true);
          for (const property of ['position', 'top', 'transform', 'translate']) {
            row.style.removeProperty(property);
          }
          rows.push(row);
          rowKeys.push(keys[offset]);
        }
        const top = content.scrollTop;
        if (top >= content.scrollHeight - content.clientHeight - 1) break;
        // Avoid a tiny final step that can leave the same virtual rows mounted.
        const end = content.scrollHeight - content.clientHeight;
        await scrollTo(end - top <= step * 1.5 ? end : top + step);
      }
    } finally {
      await scrollTo(previousTop).catch(() => {});
    }
    const copy = copies[index];
    const table = copy.querySelector('table');
    if (rows.length <= initialRowCount) continue;
    const copiedBody = table.tBodies[0];
    copiedBody.replaceChildren(...rows);
    // 虚拟表格的占位元素和偏移只用于网页滚动，打印时保留原表和列宽。
    copy.replaceChildren(table);
    for (const node of [copy, table, copiedBody]) {
      for (const property of ['position', 'inset', 'top', 'transform', 'translate',
                              'height', 'min-height', 'max-height']) {
        node.style.removeProperty(property);
      }
      node.style.setProperty('position', 'static', 'important');
      node.style.setProperty('transform', 'none', 'important');
      node.style.setProperty('height', 'auto', 'important');
      node.style.setProperty('min-height', '0', 'important');
      node.style.setProperty('max-height', 'none', 'important');
    }
  }
  // canvas 转成图片；页面上隐藏的 canvas（如二维码已另有 img 显示）直接去掉，避免重复
  const canvases = source.querySelectorAll('canvas');
  clone.querySelectorAll('canvas').forEach((canvas, index) => {
    const original = canvases[index];
    if (!original || getComputedStyle(original).display === 'none' || !original.offsetWidth) { canvas.remove(); return; }
    const image = document.createElement('img');
    try { image.src = original.toDataURL('image/png'); } catch (error) {}
    image.style.cssText = original.style.cssText;
    image.width = original.offsetWidth; image.height = original.offsetHeight;
    canvas.replaceWith(image);
  });
  if (hide) clone.querySelectorAll(hide).forEach((node) => node.remove());
  holder.appendChild(clone);
  const width = source.getBoundingClientRect().width || source.scrollWidth;
  Object.assign(wrapper.style, {position: 'absolute', left: '0', top: '0', boxSizing: 'content-box',
    width: Math.ceil(width) + 'px', background: '#fff'});
  const style = document.createElement('style');
  style.id = '__invoice_print_style';
  style.textContent = '@media print { html, body { margin: 0 !important; padding: 0 !important; height: auto !important;'
    + ' overflow: visible !important; background: #fff !important; }'
    + ' body > *:not(#__invoice_print_root) { display: none !important; }'
    + ' #__invoice_print_root { position: static !important; margin: 0 !important; max-width: none !important; }'
    + ' #__invoice_print_root tr { break-inside: avoid; }'
    + ' #__invoice_print_root, #__invoice_print_root * { visibility: visible !important; } }'
    + ' @media screen { #__invoice_print_root { left: -100000px !important; } }'
    + ' #__invoice_print_root ::-webkit-scrollbar { display: none !important; }';
  document.head.appendChild(style);
  document.body.appendChild(wrapper);
}"""


FIT_PRINT_ELEMENT = """async (availableWidth) => {
  const wrapper = document.getElementById('__invoice_print_root');
  await document.fonts.ready;
  await Promise.all([...wrapper.querySelectorAll('img')].map((image) => image.decode().catch(() => {})));
  const mainTable = '[table-id="invoice-table-main"]';
  const style = document.getElementById('__invoice_print_style');
  style.textContent += `
    @media print {
      #__invoice_print_root .invoice-info-header__title > span {
        border-bottom-color: transparent !important;
      }
      #__invoice_print_root .invoice-info-header__title > span::after {
        content: "" !important;
        position: absolute !important;
        inset: auto 0 -4px !important;
        height: 2px !important;
        box-sizing: content-box !important;
        border-block: 1px solid #a15f3b !important;
        background: none !important;
      }
      #__invoice_print_root ${mainTable},
      #__invoice_print_root ${mainTable} .t-table__content {
        display: block !important;
        position: static !important;
        height: auto !important;
        min-height: 0 !important;
        max-height: none !important;
        overflow: visible !important;
        contain: none !important;
      }
      #__invoice_print_root ${mainTable} table,
      #__invoice_print_root ${mainTable} thead,
      #__invoice_print_root ${mainTable} tbody,
      #__invoice_print_root ${mainTable} th {
        position: static !important;
        transform: none !important;
        height: auto !important;
        max-height: none !important;
      }
      #__invoice_print_root .t-table__content tbody {
        display: table-row-group !important;
        visibility: visible !important;
        content-visibility: visible !important;
      }
      #__invoice_print_root ${mainTable} .t-table__resize-line {
        display: none !important;
      }
    }
  `;
  for (const table of wrapper.querySelectorAll(mainTable)) {
    for (let node = table.parentElement; node !== wrapper; node = node.parentElement) {
      const computed = getComputedStyle(node);
      if (/flex|grid|flow-root/.test(computed.display)) {
        node.style.setProperty('display', 'block', 'important');
      }
      for (const [property, value] of Object.entries({
        height: 'auto', 'min-height': '0', 'max-height': 'none',
        overflow: 'visible', contain: 'none', 'content-visibility': 'visible',
      })) node.style.setProperty(property, value, 'important');
    }
  }
  // 明细表可能在打印样式中才有固定高度，直接展开打印副本。
  for (const node of wrapper.querySelectorAll('.t-table__content')) {
    node.style.setProperty('height', 'auto', 'important');
    node.style.setProperty('max-height', 'none', 'important');
    node.style.setProperty('overflow', 'visible', 'important');
  }
  // 在打印样式下展开其他滚动容器，再按可打印宽度缩放。
  for (let round = 0; round < 3; round++) {
    let changed = false;
    for (const node of [wrapper, ...wrapper.querySelectorAll('*')]) {
      const computed = getComputedStyle(node);
      if (/(auto|scroll|hidden)/.test(computed.overflow + computed.overflowY + computed.overflowX)
          && (node.scrollHeight > node.clientHeight + 1 || node.scrollWidth > node.clientWidth + 1)) {
        node.style.setProperty('height', 'auto', 'important');
        node.style.setProperty('max-height', 'none', 'important');
        node.style.setProperty('overflow', 'visible', 'important');
        changed = true;
      }
    }
    if (!changed) break;
  }
  const box = wrapper.getBoundingClientRect();
  let width = Math.max(box.width, wrapper.scrollWidth);
  for (const node of wrapper.querySelectorAll('*')) {
    width = Math.max(width, node.getBoundingClientRect().right - box.left);
  }
  wrapper.style.setProperty('zoom', Math.min(1, availableWidth / (width + 4)), 'important');
}"""


def wait_until_loaded(page, settings):
    """等发票详情的加载提示消失；超时不报错，返回 False 由报告记录。"""
    loading = settings.get("loading_selector", ".t-loading")
    try:
        page.wait_for_function(
            "(selector) => ![...document.querySelectorAll(selector)].some((n) => n.offsetParent !== null)",
            arg=loading, timeout=settings.get("load_timeout_ms", 30000),
        )
        return True
    except Exception:
        return False


def normalize_print_text(value):
    import unicodedata

    return "".join(unicodedata.normalize("NFKC", value).split())


def print_area_selector(settings):
    selector = settings.get("print_area_selector", "#invoice-elm.invoice-container")
    return "#invoice-elm.invoice-container" if selector == "#invoice-elm" else selector


def expected_print_items(payload):
    data = payload
    for key in ("Response", "Data", "DzfpFpxxVO", "MxzbList"):
        data = data.get(key) if isinstance(data, dict) else None
    if not isinstance(data, list) or not data:
        raise RuntimeError("查验接口未返回可核对的商品明细，未保存查验 PDF。")
    names = []
    for index, row in enumerate(data, 1):
        name = row.get("Hwhyslwfwmc") if isinstance(row, dict) else None
        if not isinstance(name, str) or not normalize_print_text(name):
            raise RuntimeError(f"查验接口第 {index} 条商品缺少有效名称，未保存查验 PDF。")
        names.append(name)
    return names


def verify_pdf_items(pdf, expected_rows):
    from collections import defaultdict
    from io import BytesIO

    from pypdf import PdfReader

    reader = PdfReader(BytesIO(pdf))
    root = reader.trailer["/Root"].get("/StructTreeRoot")

    def children(node):
        entries = node.get("/K", [])
        if hasattr(entries, "get_object"):
            entries = entries.get_object()
        return entries if isinstance(entries, list) else [entries]

    def descendants(node, role):
        for child in children(node):
            child = child.get_object() if hasattr(child, "get_object") else child
            if isinstance(child, dict):
                if child.get("/S") == role:
                    yield child
                else:
                    yield from descendants(child, role)

    tables = list(descendants(root.get_object(), "/Table")) if root else []
    if len(tables) != 1:
        raise RuntimeError("PDF 明细校验失败：无法唯一识别商品表，未保存文件。")
    rows = []
    for row in descendants(tables[0], "/TR"):
        cells = list(descendants(row, "/TD"))
        if cells:
            rows.append(cells)
    if len(rows) != len(expected_rows):
        raise RuntimeError(
            f"PDF 明细校验失败：应有 {len(expected_rows)} 条商品，实际输出 {len(rows)} 条，未保存文件。"
        )

    fragments = defaultdict(list)
    for sheet in reader.pages:
        page_id = sheet.indirect_reference.idnum
        marks = []

        def visit_operator(operator, operands, *_):
            if operator == b"BDC":
                properties = operands[1]
                marks.append(properties.get("/MCID") if isinstance(properties, dict) else None)
            elif operator == b"BMC":
                marks.append(None)
            elif operator == b"EMC" and marks:
                marks.pop()

        def visit_text(value, *_):
            if value.strip() and marks and marks[-1] is not None:
                fragments[page_id, marks[-1]].append(value)

        sheet.extract_text(visitor_operand_before=visit_operator, visitor_text=visit_text)

    def cell_text(node, page=None):
        page = node.get("/Pg", page)
        if "/MCID" in node and page is not None:
            yield from fragments.get((page.idnum, node["/MCID"]), ())
        for child in children(node):
            child = child.get_object() if hasattr(child, "get_object") else child
            if isinstance(child, int) and page is not None:
                yield from fragments.get((page.idnum, child), ())
            elif isinstance(child, dict):
                yield from cell_text(child, page)

    for index, (cells, expected) in enumerate(zip(rows, expected_rows), 1):
        if len(cells) != len(expected):
            raise RuntimeError(f"PDF 明细校验失败：第 {index} 条商品列数不一致，未保存文件。")
        for column, (cell, value) in enumerate(zip(cells, expected), 1):
            if normalize_print_text("".join(cell_text(cell))) != value:
                raise RuntimeError(f"PDF 明细校验失败：第 {index} 条商品第 {column} 列内容不一致，未保存文件。")
    return len(rows)


def element_to_pdf(page, settings, *, expected_items=(), on_rows=None):
    """将展开的发票详情按 A4 纵向分页，保留文字层。"""
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

    selector = print_area_selector(settings)
    page.locator(selector).first.wait_for(state="visible")
    try:
        page.wait_for_function(
            """selector => {
                const details = document.querySelector(selector);
                const sections = [...details.querySelectorAll('.t-table__content')];
                return !sections.length || sections.some(section =>
                    [...section.querySelectorAll('tbody tr')].some(row =>
                        row.cells.length > 1 && row.textContent.trim()
                    ));
            }""",
            arg=selector, timeout=settings.get("load_timeout_ms", 30000),
        )
    except PlaywrightTimeoutError:
        raise RuntimeError("商品明细尚未加载，未生成查验 PDF。") from None
    hide = settings.get("print_hide_selector", "#print-btn, .print-btn")
    paper_width = 210 / 25.4
    paper_height = 297 / 25.4
    margin = settings.get("print_padding_px", 40) / 96
    expected = [normalize_print_text(name) for name in expected_items]
    session = page.context.new_cdp_session(page)
    try:
        page.evaluate(ISOLATE_ELEMENT, [selector, hide, settings.get("load_timeout_ms", 30000), expected])
        # 明确使用打印样式，避免页面被设置为屏幕媒体时把整页都打印出来
        session.send("Emulation.setEmulatedMedia", {"media": "print"})
        page.evaluate(FIT_PRINT_ELEMENT, (paper_width - 2 * margin) * 96)
        if expected_items:
            rows = page.locator("#__invoice_print_root .t-table__content table").evaluate_all("""tables => {
                if (tables.length !== 1) return null;
                const table = tables[0];
                table.setAttribute('role', 'table');
                for (const row of table.rows) {
                    row.setAttribute('role', 'row');
                    for (const cell of row.cells) {
                        cell.setAttribute('role', cell.tagName === 'TH' ? 'columnheader' : 'cell');
                        // Chromium drops empty cells from PDF tags unless they have printed content.
                        if (cell.tagName === 'TD' && !cell.textContent.trim()) {
                            const space = document.createElement('span');
                            space.textContent = '\u00a0';
                            space.style.fontSize = '1px';
                            cell.append(space);
                        }
                    }
                }
                return [...table.tBodies].flatMap(body => [...body.rows]).map(row =>
                    [...row.cells].map(cell => cell.textContent));
            }""")
            if rows is None:
                raise RuntimeError("无法唯一识别打印副本的商品表，未保存查验 PDF。")
            expected_rows = [[normalize_print_text(cell) for cell in row] for row in rows]
            actual = [row[0] if row else "" for row in expected_rows]
            if actual != expected:
                first = next((i for i, (a, b) in enumerate(zip(actual, expected), 1)
                              if a != b), min(len(actual), len(expected)) + 1)
                raise RuntimeError(
                    f"打印副本商品与查验结果不一致：接口 {len(expected)} 条，"
                    f"打印副本 {len(actual)} 条，第 {first} 条起有差异。"
                )
        result = session.send("Page.printToPDF", {
            "printBackground": True,
            "generateTaggedPDF": bool(expected_items),
            "paperWidth": paper_width,
            "paperHeight": paper_height,
            "marginTop": margin, "marginBottom": margin,
            "marginLeft": margin, "marginRight": margin,
        })
    finally:
        try:
            session.send("Emulation.setEmulatedMedia", {"media": ""})
        finally:
            session.detach()
        page.evaluate("() => { document.getElementById('__invoice_print_root')?.remove();"
                      " document.getElementById('__invoice_print_style')?.remove(); }")
    pdf = base64.b64decode(result["data"])
    if expected_items:
        count = verify_pdf_items(pdf, expected_rows)
        if on_rows:
            on_rows(count)
    return pdf


def save_result_pdf(page, settings, save_as, *, expected_items=(), on_rows=None):
    mode = settings.get("save_mode", "element")
    if mode == "element":
        if not expected_items:
            raise RuntimeError("未取得可核对的商品明细，未保存查验 PDF。")
        pdf = element_to_pdf(page, settings, expected_items=expected_items, on_rows=on_rows)
    elif mode == "screenshot":
        target = page.locator(settings.get("print_selector") or settings["result_selector"])
        target.wait_for(state="visible")
        pdf = jpeg_to_pdf(target.screenshot(type="jpeg", quality=95))
    else:
        pdf = print_to_pdf(page, settings)
    with open(save_as, "xb") as writer:
        writer.write(pdf)


def read_imported_fields(page, fields, timeout):
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

    try:
        return page.wait_for_function(
            """fields => {
                const values = Object.fromEntries(Object.entries(fields).map(([name, selector]) => {
                    const node = document.querySelector(selector);
                    return [name, String(node?.value ?? node?.innerText ?? '').trim()];
                }));
                return Object.values(values).every(Boolean) ? values : false;
            }""",
            arg=fields, timeout=timeout,
        ).json_value()
    except PlaywrightTimeoutError as error:
        missing = page.evaluate(
            """fields => Object.entries(fields).filter(([, selector]) => {
                const node = document.querySelector(selector);
                return !String(node?.value ?? node?.innerText ?? '').trim();
            }).map(([name]) => name)""", fields,
        )
        details = f'（{"、".join(missing)}）' if missing else ''
        raise TimeoutError(f'上传接口已返回成功，但网页未在限时内回填发票字段{details}。') from error


def wait_for_captcha_answer(page, settings, on_captcha, notice=""):
    picture = page.locator(settings["captcha_image_selector"]).first
    max_age = settings.get("manual_timeout_ms", 180000) / 1000
    refreshes = 0
    while True:
        prompt, rule, image, src = read_captcha(page, settings)
        shown = time.monotonic()
        code = on_captcha(f"{notice}。{prompt}" if notice else prompt, rule, image)
        changed = (picture.get_attribute("src") or "") != src
        if code and not changed and time.monotonic() - shown < max_age:
            return code, src, prompt, rule, refreshes
        if not changed:
            refresh_captcha(page, settings, src)
        notice = "验证码已更新，请重新输入" if code else ""
        refreshes += 1


def run(browser, settings, sample, report, *, on_manual=None, on_captcha=None, save_as=None,
        on_keep_open=None, on_progress=None, tab_context=None):
    """on_captcha(提示, 规则, 图片字节) 返回人工输入的验证码；返回 None 表示换一张。"""
    if save_as and settings.get("save_mode") == "screenshot" and not (
        settings.get("print_selector") or settings.get("result_selector")
    ):
        raise ValueError("截图另存需要配置 print_selector 或 result_selector")
    endpoints = {}
    for step in ("import", "verify"):
        endpoints[step] = endpoint(settings[step]["url"])
        if not {"success_field", "success_value"} <= settings[step].keys():
            raise ValueError(f"{step} 需要配置业务成功字段和预期值")

    # 不拦截、不改写任何请求，页面与手动打开时一致；程序只旁听接口响应
    context = tab_context if tab_context is not None else browser.new_context()
    page_errors = []
    requests_log = []
    page = None
    try:
        if save_as and settings.get("save_mode") == "print_button":
            # 只有走页面打印按钮时才拦截 window.print，默认方式不改动页面
            context.add_init_script(PRINT_HOOK)
        page = context.new_page()
        # 记录页面自身的报错，用于判断网站回填等脚本是否执行失败
        page.on("pageerror", lambda error: page_errors.append(f"pageerror: {error}"))
        page.on("console", lambda message: message.type == "error" and page_errors.append(
            f"console: {message.text[:300]}"))
        page.on("request", lambda request: request.resource_type in ("xhr", "fetch") and requests_log.append(
            f"{request.method} {urlsplit(request.url).path}"))
        # 记录请求失败及原因（如网络中断、被浏览器取消、跨域失败），区分「慢」和「失败」
        page.on("requestfailed", lambda request: request.resource_type in ("xhr", "fetch") and requests_log.append(
            f"失败 {request.method} {urlsplit(request.url).path}：{request.failure}"))
        page.on("response", lambda response: response.request.resource_type in ("xhr", "fetch")
                and not response.ok and requests_log.append(
                    f"HTTP {response.status} {response.request.method} {urlsplit(response.url).path}"))
        page.set_default_timeout(settings.get("timeout_ms", 15000))
        if on_progress:
            on_progress("打开查验页", None)
        page.goto(settings["url"], wait_until="domcontentloaded")
        if on_progress:
            on_progress("正在上传", None)
        # 全程记录导入接口响应：有的页面选完文件就上传，点导入前响应可能已经返回
        import_settings = settings["import"]
        import_responses = []
        page.on("response", lambda response: (
            response.request.method == import_settings.get("method", "POST").upper()
            and endpoint(response.url) == endpoints["import"]
            and import_responses.append(response)
        ))
        click(page, settings.get("open_import_selector"), settings.get("open_import_button", "导入发票"))
        choose_button = settings.get("choose_file_selector")
        choose_name = settings.get("choose_file_button", "选择文件")
        chooser_target = page.locator(choose_button) if choose_button else page.get_by_role(
            "button", name=choose_name, exact=True)
        if chooser_target.count():
            # 与手动操作一致：点击页面的「选择文件」按钮，通过文件选择框交给页面组件
            with page.expect_file_chooser() as chooser:
                chooser_target.first.click()
            chooser.value.set_files(sample)
        else:
            page.locator(settings.get("file_selector", 'input[type="file"]')).set_input_files(sample)
        # 等页面显示所选文件名，组件处理完毕后再点导入
        try:
            page.get_by_text(Path(sample).name, exact=False).first.wait_for(state="visible", timeout=5000)
        except Exception:
            pass
        page.wait_for_timeout(settings.get("import_delay_ms", 800))
        if import_responses:
            # 选完文件页面已自行解析，仍需点击弹窗的「导入」，网站才会关闭弹窗并回填表单
            response = check_response(import_responses[-1], import_settings)
            selector = import_settings.get("selector")
            button = page.locator(selector) if selector else page.get_by_role(
                "button", name=import_settings["button"], exact=True)
            if button.first.is_visible():
                button.first.click()
        else:
            response = click_and_check(page, import_settings, endpoints["import"], requests_log=requests_log)
        dialog = settings.get("import_dialog_selector")
        if dialog:
            # 等导入弹窗关闭，避免遮挡后续的验证码输入框
            page.locator(dialog).first.wait_for(state="hidden")
        # 等网站自己完成回填和后续请求
        page.wait_for_timeout(settings.get("after_import_ms", 1500))
        try:
            body = response.json()
        except Exception:
            body = response.text()[:500]
        report.append({"step": "import", "http_status": response.status, "response": body})
        fields = settings.get("page_fields", {})
        if fields:
            if on_progress:
                on_progress("等待发票回填", None)
            values = read_imported_fields(page, fields, settings.get("fill_timeout_ms", 10000))
            report.append({"step": "page_fields", "values": values})
        if on_progress:
            on_progress("加载验证码", None)
        trigger = settings.get("captcha_trigger_selector", settings.get("test_code_selector"))
        if trigger and settings.get("test_code") is None:
            # 点击验证码输入框，触发页面加载验证码图片和提示
            page.locator(trigger).first.click()
        manual_timeout = None
        captcha_callback = on_captcha and settings.get("captcha_image_selector")
        if settings.get("test_code") is not None:
            page.locator(settings["test_code_selector"]).fill(settings["test_code"])
        elif captcha_callback:
            # 在自测窗口中显示验证码图片和提示，由人工看图输入
            code, src, prompt, rule, refreshes = wait_for_captcha_answer(page, settings, on_captcha)
            report.append({"step": "captcha_prompt", "text": prompt, "rule": rule, "refreshes": refreshes})
            page.locator(settings["test_code_selector"]).fill(code)
        else:
            if settings.get("captcha_prompt_selector"):
                prompt = read_page_text(page, settings["captcha_prompt_selector"])
                report.append({"step": "captcha_prompt", "text": prompt, "rule": captcha_rule(prompt)})
            if on_manual:
                on_manual()
            manual_timeout = settings.get("manual_timeout_ms", 180000)
            if manual_timeout <= 0:
                raise ValueError("manual_timeout_ms 必须大于 0")
        if on_progress:
            on_progress("查验中", None)
        while True:
            try:
                verification = click_and_check(
                    page, settings["verify"], endpoints["verify"],
                    manual_timeout=manual_timeout, requests_log=requests_log,
                )
                break
            except CaptchaRejected as error:
                if not captcha_callback or settings.get("test_code") is not None:
                    raise
                picture = page.locator(settings["captcha_image_selector"]).first
                if (picture.get_attribute("src") or "") == src:
                    refresh_captcha(page, settings, src)
                code, src, *_ = wait_for_captcha_answer(page, settings, on_captcha, str(error))
                page.locator(settings["test_code_selector"]).fill(code)
                if on_progress:
                    on_progress("查验中", None)
        report.append({"step": "verify", "http_status": verification.status})
        if settings.get("result_selector"):
            page.locator(settings["result_selector"]).wait_for(state="visible")
            report.append({"step": "result", "visible": True})
        if save_as:
            expected_items = []
            if settings.get("save_mode", "element") == "element":
                expected_items = expected_print_items(verification.json())
                if on_progress:
                    on_progress("核对商品明细", len(expected_items))
                page.locator(print_area_selector(settings)).first.wait_for(state="visible")
                loaded = wait_until_loaded(page, settings)
                report.append({"step": "detail", "loaded": loaded})
                report[-1]["expected_items"] = len(expected_items)
            verified_count = None

            def record_pdf_count(count):
                nonlocal verified_count
                verified_count = count

            save_result_pdf(page, settings, save_as, expected_items=expected_items, on_rows=record_pdf_count)
            report.append({"step": "save", "path": str(save_as),
                           "items_verified": verified_count})
    finally:
        if settings.get("keep_open") and page is not None and not page.is_closed():
            # 保留浏览器供人工操作，用户关闭页面窗口后再结束
            if on_keep_open:
                # 把当前错误（如有）立即告诉界面，不必等浏览器关闭
                error = sys.exc_info()[1]
                on_keep_open(str(error) if error else None)
            try:
                if not page.is_closed():
                    page.wait_for_event("close", timeout=0)
            except Exception:
                pass
        if page_errors:
            report.append({"step": "page_errors", "errors": page_errors[:20]})
        try:
            if tab_context is None:
                context.close()
            elif page is not None:
                page.close()
        except Exception:
            pass  # 用户可能已直接关闭整个浏览器


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=argparse.FileType(encoding="utf-8"))
    parser.add_argument("sample", help="脱敏样票路径")
    parser.add_argument("--headed", action="store_true", help="显示浏览器")
    parser.add_argument("--channel", help="本机浏览器通道，例如 msedge")
    parser.add_argument("--save-as", help="查验结果另存的 PDF 路径，文件已存在时报错")
    args = parser.parse_args()

    from playwright.sync_api import sync_playwright

    report = []
    try:
        settings = json.load(args.config)
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(
                headless=not args.headed and settings.get("test_code") is not None,
                channel=args.channel,
            )
            try:
                run(browser, settings, args.sample, report, save_as=args.save_as)
            finally:
                browser.close()
    except Exception as error:
        print(json.dumps({"passed": False, "steps": report, "error": str(error)}, ensure_ascii=False))
        return 1
    print(json.dumps({"passed": True, "steps": report}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
