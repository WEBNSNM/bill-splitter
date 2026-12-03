import random
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pypdf import PdfReader, PdfWriter

from bill_splitter.invoice_upload import prepare_invoice


class InvoiceUploadTests(unittest.TestCase):
    def test_small_invoice_is_used_directly(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invoice.pdf"
            writer = PdfWriter()
            writer.add_blank_page(100, 100)
            writer.write(source)
            self.assertEqual(prepare_invoice(source, Path(directory) / "upload"), source)

    def test_large_image_invoice_is_compressed_without_modifying_original(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invoice.pdf"
            image = Image.frombytes("RGB", (1000, 1000), random.Random(1).randbytes(3_000_000))
            image.save(source, "PDF", quality=95)
            original = source.read_bytes()
            self.assertGreater(len(original), 500_000)

            destination = Path(directory) / "upload"
            destination.mkdir()
            prepared = prepare_invoice(source, destination)

            self.assertEqual(prepared, destination / source.name)
            self.assertLess(prepared.stat().st_size, 500_000)
            self.assertEqual(source.read_bytes(), original)
            with prepared.open("rb") as stream:
                self.assertEqual(len(PdfReader(stream).pages), 1)

    def test_uncompressible_size_is_reported_without_a_partial_copy(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "invoice.pdf"
            writer = PdfWriter()
            writer.add_blank_page(100, 100)
            writer.write(source)
            destination = root / "upload"
            destination.mkdir()
            with self.assertRaisesRegex(ValueError, "500 KB"):
                prepare_invoice(source, destination, limit=100)
            self.assertEqual(list(destination.iterdir()), [])
