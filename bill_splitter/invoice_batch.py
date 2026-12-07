"""Batch scheduling and verification results shared by both invoice tabs."""

import asyncio
import csv
import queue
import tempfile
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path


@dataclass
class InvoiceResult:
    source: Path
    status: str = '排队'
    interface_count: int | None = None
    pdf_count: int | None = None
    reason: str = ''
    output: Path | None = None

    def finish(self):
        if not self.output or self.pdf_count is None or self.interface_count != self.pdf_count:
            self.status, self.reason = '待复核', '查验 PDF 商品明细未通过完整性核对'
        else:
            self.status, self.reason = '通过', ''


class VerificationPaused(ValueError):
    pass


class InvoiceStopped(ValueError):
    pass


async def process_batch(results, concurrency, verify, publish, stop=None):
    if not 1 <= concurrency <= 10:
        raise ValueError('并发数须为 1–10')
    pending = iter(results)
    paused = False

    async def worker():
        nonlocal paused
        while not paused and not (stop and stop.is_set()):
            result = next(pending, None)
            if result is None:
                return
            result.status = '准备发票'
            publish(result)
            try:
                await verify(result)
                result.finish()
            except Exception as error:
                if isinstance(error, VerificationPaused):
                    paused = True
                result.status = '已停止' if isinstance(error, InvoiceStopped) else '失败'
                result.reason = str(error)
            publish(result)

    await asyncio.gather(*(worker() for _ in range(min(concurrency, len(results)))))
    for result in pending:
        result.status = '未处理'
        result.reason = '网站限制，已暂停发起新查验' if paused else '已停止'
        publish(result)


def create_batch_directory(parent):
    name = f'发票查验{date.today().isoformat()}'
    directory = parent / name
    sequence = 2
    while True:
        try:
            directory.mkdir()
        except FileExistsError:
            directory = parent / f'{name}_{sequence}'
            sequence += 1
        else:
            return directory


def write_batch_report(path, results):
    def cell(value):
        text = str(value or '')
        return "'" + text if text.lstrip().startswith(('=', '+', '-', '@')) else text

    with path.open('x', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['源发票', '接口商品条数', '查验PDF商品条数',
                         '状态', '原因', '查验PDF'])
        for result in results:
            writer.writerow([str(result.source), result.interface_count,
                             result.pdf_count, result.status, cell(result.reason),
                             str(result.output or '')])


def find_verified_invoices(directory, sources):
    candidates = {}
    for source in sources:
        try:
            candidates[source.resolve()] = (source, source.stat().st_mtime_ns)
        except OSError:
            continue
    verified = {}
    for report in directory.glob('发票查验*/查验报告.csv'):
        try:
            report_time = report.stat().st_mtime_ns
            with report.open(encoding='utf-8-sig', newline='') as stream:
                for row in csv.DictReader(stream):
                    if row.get('状态') != '通过' or not row.get('源发票') or not row.get('查验PDF'):
                        continue
                    source, modified = candidates.get(Path(row['源发票']).resolve(), (None, None))
                    if source is None or source in verified or modified > report_time:
                        continue
                    saved = Path(row['查验PDF'])
                    if saved.suffix.lower() == '.pdf' and saved.is_file():
                        verified[source] = InvoiceResult(source, '已查验', output=saved)
        except (OSError, UnicodeError, csv.Error):
            continue
    return verified


def run_invoice(browser, settings, result, target, on_captcha, publish, **callbacks):
    from invoice_browser_test import run

    from .invoice_upload import prepare_invoice

    steps = []

    def progress(status, count):
        result.status = status
        if count is not None:
            result.interface_count = count
        publish(result)

    with tempfile.TemporaryDirectory(prefix='invoice-upload-') as directory:
        prepared = prepare_invoice(result.source, Path(directory))
        run(browser, settings, prepared, steps, save_as=target, on_captcha=on_captcha,
            on_progress=progress, **callbacks)
    saved = next(step for step in steps if step['step'] == 'save')
    result.pdf_count = saved['items_verified']
    result.output = target
    return steps


def run_batch(results, settings, directory, concurrency, events, stop):
    from playwright.async_api import async_playwright
    from playwright.sync_api import sync_playwright

    from .invoices import verification_name

    def publish(result):
        events.put(('status', replace(result)))

    def verify_one(result, endpoint, target):
        answers = queue.Queue()

        def captcha(prompt, rule, image):
            result.status = '等待验证码'
            publish(result)
            events.put(('captcha', result.source, prompt, rule, image, answers))
            while not stop.is_set():
                try:
                    answer = answers.get(timeout=0.2)
                except queue.Empty:
                    continue
                if not stop.is_set():
                    return answer
            raise InvoiceStopped('已停止本张查验')

        with sync_playwright() as playwright:
            browser = playwright.chromium.connect_over_cdp(endpoint)
            try:
                run_invoice(browser, batch_settings, result, target, captcha, publish,
                            tab_context=browser.contexts[0])
            finally:
                browser.close()

    async def start():
        async with async_playwright() as playwright:
            with tempfile.TemporaryDirectory(prefix='invoice-edge-') as profile:
                # A temporary Edge profile provides a loopback CDP port for the worker connections.
                host = await playwright.chromium.launch_persistent_context(
                    profile, channel='msedge', headless=False, chromium_sandbox=True,
                    args=['--remote-debugging-port=0', '--remote-debugging-address=127.0.0.1'],
                )
                try:
                    port = (Path(profile) / 'DevToolsActivePort').read_text().splitlines()[0]
                    endpoint = f'http://127.0.0.1:{int(port)}'
                    # Keep the batch window available between groups of invoice tabs.
                    overview = host.pages[0] if host.pages else await host.new_page()
                    await overview.set_content('<title>批量发票查验</title><h1>批量发票查验</h1>')
                    reserved = set()

                    def prepare_name(source):
                        try:
                            return verification_name(source)
                        except Exception:
                            return f'{source.stem}查验'

                    async def verify(result):
                        stem = await asyncio.to_thread(prepare_name, result.source)
                        if stop.is_set():
                            raise InvoiceStopped('已停止本张查验')
                        target = directory / f'{stem}.pdf'
                        number = 2
                        while target.name.casefold() in reserved or target.exists():
                            target = directory / f'{stem}_{number}.pdf'
                            number += 1
                        reserved.add(target.name.casefold())
                        await asyncio.to_thread(verify_one, result, endpoint, target)

                    await process_batch(results, concurrency, verify, publish, stop)
                finally:
                    await host.close()

    if not settings.get('captcha_image_selector') or settings.get('test_code') is not None:
        raise ValueError('批量查验需要配置人工验证码图片')
    if settings.get('save_mode', 'element') != 'element':
        raise ValueError('批量查验需要使用支持商品明细核对的默认保存模式')
    batch_settings = {**settings, 'keep_open': False}
    asyncio.run(start())
