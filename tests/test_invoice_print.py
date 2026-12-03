import io
import re
import unittest

from pypdf import PdfReader

from invoice_browser_test import element_to_pdf, expected_print_items, save_result_pdf


class InvoicePrintTests(unittest.TestCase):
    def test_requires_complete_source_list_before_saving(self):
        def response(items):
            return {"Response": {"Data": {"DzfpFpxxVO": {"MxzbList": items}}}}

        self.assertEqual(expected_print_items(response([
            {"Hwhyslwfwmc": "白菜"}, {"Hwhyslwfwmc": "白菜"},
        ])), ["白菜", "白菜"])
        for payload in ({}, response([]), response([None]), response([{"Hwhyslwfwmc": " "}])):
            with self.subTest(payload=payload), self.assertRaisesRegex(RuntimeError, "接口.*商品"):
                expected_print_items(payload)
        with self.assertRaisesRegex(RuntimeError, "未取得.*商品明细"):
            save_result_pdf(None, {}, None)

    def test_print_expands_fixed_height_detail_table(self):
        try:
            from playwright.sync_api import Error, sync_playwright
        except ImportError:
            self.skipTest("Playwright is not installed")

        with sync_playwright() as playwright:
            try:
                browser = playwright.chromium.launch(channel="msedge")
            except Error as error:
                if "distribution 'msedge' is not found" in str(error):
                    self.skipTest("Microsoft Edge is not installed")
                raise
            try:
                page = browser.new_page()
                items = [f"PRODUCT-{index:03}" for index in range(1, 221)]
                rows = "".join(f"<tr><td>{item}</td><td>AMOUNT-{item[-3:]}</td></tr>" for item in items)
                page.set_content(rf"""
                    <style>
                        #invoice-elm, table {{ width: 1056px; }}
                        td {{ box-sizing: border-box; height: 25px; padding: 0; }}
                        table {{ border-spacing: 0; }}
                        .invoice-info-header__title {{ height: 80px; position: relative; }}
                        .invoice-info-header__title span {{
                            position: absolute; left: 50%; top: 50%; font-size: 14px;
                            transform: translate(-50%, -50%) scale(2);
                            border-bottom: 4px double #a15f3b;
                        }}
                        .invoice-body {{ display: flex; flex-direction: column; overflow: clip; }}
                        .t-table__content {{ height: 260px; overflow: auto; position: relative; }}
                        .t-table__content table {{ position: absolute; }}
                        td:last-child {{ text-align: right; }}
                        @media print {{
                            .t-table__content {{
                                height: 260px !important;
                                max-height: 260px !important;
                                overflow: auto !important;
                            }}
                        }}
                    </style>
                    <div class="invoice-dialog">
                    <p>OUTSIDE-INVOICE</p>
                    <div id="invoice-elm" class="invoice-container">
                        <h1 class="invoice-info-header__title"><span>INVOICE HEADER</span></h1>
                        <div class="invoice-body">
                            <div table-id="invoice-table-main">
                                <div class="t-table__content">
                                    <div style="height: {len(items) * 25}px"></div>
                                    <table><tbody></tbody></table>
                                </div>
                            </div>
                        </div>
                        <p>INVOICE TOTAL</p>
                    </div>
                    </div>
                    <script>
                        const content = document.querySelector('.t-table__content');
                        const tbody = content.querySelector('tbody');
                        const rows = {rows!r}.match(/<tr>.*?<\/tr>/g);
                        function render() {{
                            const first = Math.floor(content.scrollTop / 25);
                            tbody.innerHTML = rows.slice(first, first + 12).join('');
                            [...tbody.rows].forEach((row, index) => row.dataset.index = first + index);
                            tbody.closest('table').style.top = first * 25 + 'px';
                        }}
                        let pending;
                        content.addEventListener('scroll', () => {{
                            clearTimeout(pending);
                            pending = setTimeout(render, 120);
                        }});
                        setTimeout(render, 350);
                    </script>
                """)
                pdf = PdfReader(io.BytesIO(element_to_pdf(page, {}, expected_items=items)))
                self.assertEqual(len(pdf.pages), 4)
                for sheet in pdf.pages:
                    self.assertAlmostEqual(float(sheet.mediabox.width), 595.28, delta=2)
                    self.assertAlmostEqual(float(sheet.mediabox.height), 841.89, delta=2)
                printed = "\n".join(sheet.extract_text() for sheet in pdf.pages)
                self.assertNotIn("OUTSIDE-INVOICE", printed)
                self.assertEqual(
                    re.findall(r"PRODUCT-\d{3}", printed),
                    items,
                )
                self.assertGreater(printed.index("INVOICE TOTAL"), printed.index(items[-1]))
                self.assertIn(items[-1], pdf.pages[-1].extract_text())
                self.assertEqual(
                    re.findall(r"AMOUNT-\d{3}", printed),
                    [item.replace("PRODUCT", "AMOUNT") for item in items],
                )
                self.assertEqual(page.locator("#__invoice_print_root").count(), 0)
                self.assertEqual(page.locator(".t-table__content tbody tr").count(), 12)
                self.assertEqual(page.locator(".t-table__content").evaluate("(node) => node.scrollTop"), 0)
                page.set_content(f'<div id="invoice-elm" class="invoice-container"><h1>Invoice</h1>'
                                 f'<div class="t-table__content" style="height:260px;overflow:auto">'
                                 f'<table><tbody>{rows}</tbody></table><div style="height:30px"></div></div></div>')
                page.locator(".t-table__content").evaluate(
                    "(node) => node.addEventListener('scroll', () => window.didScroll = true)"
                )
                full_pdf = PdfReader(io.BytesIO(element_to_pdf(page, {"load_timeout_ms": 300}, expected_items=items)))
                self.assertEqual(re.findall(r"PRODUCT-\d{3}", "\n".join(
                    sheet.extract_text() for sheet in full_pdf.pages
                )), items)
                self.assertFalse(page.evaluate("Boolean(window.didScroll)"))
                page.locator(".t-table__content").evaluate("""node => {
                    const body = node.querySelector('tbody');
                    const complete = body.innerHTML;
                    body.replaceChildren(...Array.from(body.rows).slice(0, 64));
                    const observer = new MutationObserver(() => {
                        if (!node.style.height) body.innerHTML = complete;
                    });
                    observer.observe(node, {attributes: true, attributeFilter: ['style']});
                }""")
                expanded_pdf = PdfReader(io.BytesIO(element_to_pdf(page, {}, expected_items=items)))
                self.assertEqual(re.findall(r"PRODUCT-\d{3}", "\n".join(
                    sheet.extract_text() for sheet in expanded_pdf.pages
                )), items)
                self.assertEqual(page.locator(".t-table__content").evaluate("(node) => node.style.height"), "260px")
                page.set_content('<div id="invoice-elm" class="invoice-container"><h1>Invoice</h1><div class="t-table__content">'
                                 '<table><tr><td>PRODUCT-001</td><td>1</td></tr></table></div></div>')
                with self.assertRaisesRegex(RuntimeError, "接口 220 条，打印副本 1 条"):
                    element_to_pdf(page, {}, expected_items=items)
                page.locator(".t-table__content tbody").evaluate("(body) => body.replaceChildren()")
                with self.assertRaisesRegex(RuntimeError, "商品明细尚未加载"):
                    element_to_pdf(page, {"load_timeout_ms": 150})
                page.set_content('''
                    <style>@media print { tr.omitted { display: none; } }</style>
                    <div id="invoice-elm" class="invoice-container">
                      <div class="t-table__content"><table><tbody>
                        <tr><td>PRODUCT-001</td><td>1.00</td></tr>
                        <tr class="omitted"><td>PRODUCT-002</td><td>2.00</td></tr>
                      </tbody></table></div>
                      <p>Remark: PRODUCT-002</p>
                    </div>''')
                with self.assertRaisesRegex(RuntimeError, "PDF 明细校验失败"):
                    element_to_pdf(page, {}, expected_items=["PRODUCT-001", "PRODUCT-002"])
                page.set_content('''
                    <style>@media print { .omitted { opacity: 0; } }</style>
                    <div id="invoice-elm" class="invoice-container">
                      <div class="t-table__content"><table><tbody>
                        <tr><td>同名<br>商品</td><td></td><td>1.00</td></tr>
                        <tr><td>同名商品</td><td></td><td><span class="omitted">2.00</span></td></tr>
                      </tbody></table></div>
                      <p>Remark: 2.00</p>
                    </div>''')
                with self.assertRaisesRegex(RuntimeError, "PDF 明细校验失败.*第 2 条"):
                    element_to_pdf(page, {}, expected_items=["同名商品", "同名商品"])
                page.locator('td span.omitted').evaluate("node => node.classList.remove('omitted')")
                element_to_pdf(page, {}, expected_items=["同名商品", "同名商品"])
            finally:
                browser.close()
