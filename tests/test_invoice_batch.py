import asyncio
import csv
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from bill_splitter.invoice_batch import InvoiceResult, VerificationPaused, process_batch, write_batch_report


class BatchTests(unittest.IsolatedAsyncioTestCase):
    def test_history_skips_only_passed_sources_with_saved_pdfs(self):
        from bill_splitter.invoice_batch import find_verified_invoices

        with tempfile.TemporaryDirectory() as directory:
            parent = Path(directory)
            batch = parent / '发票查验2026-12-07'
            batch.mkdir()
            source = parent / 'source.pdf'
            source.touch()
            saved = batch / 'saved.pdf'
            saved.touch()
            missing = parent / 'missing.pdf'
            failed = parent / 'failed.pdf'
            same_name = parent / 'other' / source.name
            write_batch_report(batch / '查验报告.csv', [
                InvoiceResult(source, '通过', 2, 2, output=saved),
                InvoiceResult(missing, '通过', 2, 2, output=batch / 'missing.pdf'),
                InvoiceResult(failed, '失败', output=saved),
            ])
            results = find_verified_invoices(parent, [source, missing, failed, same_name])
            self.assertEqual(set(results), {source})
            self.assertEqual(results[source].output, saved)
            self.assertEqual(results[source].status, '已查验')

    def test_creates_separate_dated_batch_directories(self):
        from bill_splitter.invoice_batch import create_batch_directory

        with tempfile.TemporaryDirectory() as directory:
            parent = Path(directory)
            with patch('bill_splitter.invoice_batch.date') as batch_date:
                batch_date.today.return_value = date(2026, 12, 3)
                first = create_batch_directory(parent)
                (first / '查验报告.csv').touch()
                second = create_batch_directory(parent)
            self.assertEqual(first, parent / '发票查验2026-12-03')
            self.assertEqual(second, parent / '发票查验2026-12-03_2')
            self.assertTrue((first / '查验报告.csv').is_file())
            self.assertTrue(second.is_dir())

    async def test_bounded_concurrency_and_failure_isolation(self):
        active = peak = 0
        entered = []
        started = asyncio.Event()
        files = [Path(f'{index}.pdf') for index in range(4)]

        async def verify(result):
            nonlocal active, peak
            active += 1
            peak = max(peak, active)
            entered.append(result.source)
            if len(entered) == 2:
                started.set()
            await started.wait()
            active -= 1
            if result.source == files[0]:
                raise ValueError('导入失败')
            result.interface_count = result.pdf_count = 2
            result.output = Path('checked.pdf')

        results = [InvoiceResult(path) for path in files]
        await asyncio.wait_for(process_batch(results, 2, verify, lambda result: None), 2)
        self.assertEqual(peak, 2)
        self.assertEqual([r.status for r in results], ['失败', '通过', '通过', '通过'])
        results[-1].pdf_count = 3
        results[-1].finish()
        self.assertEqual(results[-1].status, '待复核')

    def test_report_shows_interface_and_pdf_counts(self):
        result = InvoiceResult(Path('source.pdf'), interface_count=2, pdf_count=2, output=Path('checked.pdf'))
        result.finish()
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'report.csv'
            write_batch_report(path, [result])
            with path.open(encoding='utf-8-sig', newline='') as stream:
                rows = list(csv.reader(stream))
        self.assertEqual(rows[0], ['源发票', '接口商品条数', '查验PDF商品条数', '状态', '原因', '查验PDF'])
        self.assertEqual(rows[1], ['source.pdf', '2', '2', '通过', '', 'checked.pdf'])

    async def test_rate_limit_leaves_pending_items_unprocessed(self):
        results = [InvoiceResult(Path(f'{index}.pdf')) for index in range(3)]

        async def verify(result):
            raise VerificationPaused('查验过于频繁')

        await process_batch(results, 1, verify, lambda result: None)
        self.assertEqual([r.status for r in results], ['失败', '未处理', '未处理'])
