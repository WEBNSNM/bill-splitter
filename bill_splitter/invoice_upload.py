from io import BytesIO

from PIL import Image
from pypdf import PdfWriter


UPLOAD_LIMIT = 500_000


def prepare_invoice(source, temporary_directory, *, limit=UPLOAD_LIMIT):
    """Return a PDF for upload, keeping the original untouched."""
    if source.stat().st_size < limit:
        return source

    target = temporary_directory / source.name
    with source.open("rb") as stream:
        writer = PdfWriter(clone_from=stream)
        for page in writer.pages:
            page.compress_content_streams()
        # A second pass can merge images whose separate, identical masks were merged in the first pass.
        for _ in range(2):
            writer.compress_identical_objects()
            with BytesIO() as output:
                writer.write(output)
                if output.tell() < limit:
                    target.write_bytes(output.getbuffer())
                    return target

        # Leave masks and transparency alone, and keep line art lossless.
        images = {}
        for page in writer.pages:
            for image in page.images:
                ref = image.indirect_reference
                if ref is None or ref.idnum in images:
                    continue
                obj = ref.get_object()
                if "/SMask" in obj or "/Mask" in obj or obj.get("/ImageMask"):
                    continue
                if image.image is not None and image.image.mode in ("RGB", "L", "CMYK"):
                    images[ref.idnum] = (image, image.image)

        if images:
            for max_dimension, quality in ((2200, 80), (1600, 65), (1200, 55), (1000, 45)):
                for image, original in images.values():
                    resized = original.copy()
                    resized.thumbnail((max_dimension, max_dimension), Image.Resampling.LANCZOS)
                    image.replace(resized, quality=quality)
                with BytesIO() as output:
                    writer.write(output)
                    if output.tell() < limit:
                        target.write_bytes(output.getbuffer())
                        return target

    raise ValueError("无法将发票压缩到 500 KB 以下，请选择更小的 PDF。")
