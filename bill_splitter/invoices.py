import re
import shutil
import unicodedata
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

from pypdf import PdfReader

from .invoice_ocr import read_invoice_images

VERIFICATION_HEADER = re.compile(r'当\s*日\s*查\s*验\s*次\s*数|查\s*验\s*时\s*间')
SMALL_AMOUNT = re.compile(
    r'[（(]\s*小\s*写\s*[）)]\s*(?P<leading_minus>[-−－])?\s*[¥￥]?\s*'
    r'(?P<minus>[-−－])?\s*(?P<number>(?:\d{1,3}(?:,\d{3})+|\d+)(?:[.．·]\d{1,2})?)'
    r'(?=\s|$)'
)
REMARK_LABEL = re.compile(r'备\s*注\s*[:：]?')
VERTICAL_REMARK_LABEL = re.compile(r'(?m)^[^\S\n]*备[^\S\n]+|^[^\S\n]*注[^\S\n]*(?=$)')


def _amount_value(match):
    number = match['number'].replace(',', '').replace('．', '.').replace('·', '.')
    sign = '-' if match['leading_minus'] or match['minus'] else ''
    return Decimal(sign + number)


def _name_from_fields(note, amount):
    segments = (segment.strip() for segment in re.split(r'[;；\n]', note))
    schools = {segment for segment in segments if segment.startswith('成都市')}
    if len(schools) > 1:
        raise ValueError('备注中有多个学校相关条目，请核对')
    note = next(iter(schools)) if schools else ''.join(line.strip() for line in note.splitlines())
    note = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', note).strip(' .')
    if not note:
        raise ValueError('备注为空')
    return f'{note}（{amount:.2f}）'


def _name_from_text(text):
    match = SMALL_AMOUNT.search(text)
    if not match:
        raise ValueError('找不到小写金额')
    area = re.split(r'开\s*票\s*人', text[match.end():], maxsplit=1)
    if len(area) != 2:
        raise ValueError('无法确定备注栏')
    note, count = REMARK_LABEL.subn('', area[0], count=1)
    if not count:
        note, count = VERTICAL_REMARK_LABEL.subn('', area[0])
        if count != 2:
            raise ValueError('无法确定备注栏')
    return _name_from_fields(note, _amount_value(match))


def _normalize_radicals(text):
    # 浏览器生成的 PDF 常把「日」「小」等字映射成康熙部首码位（如 ⽇ ⼩），只把部首块转回常用汉字，
    # 其余字符（全角括号、全角数字等）保持原样，避免改变已有命名结果
    return ''.join(
        unicodedata.normalize('NFKC', char) if '⺀' <= char <= '⿟' else char
        for char in text
    )


def _page_text(page):
    # 部分浏览器生成的 PDF 在版面模式下提取为空，此时退回普通模式
    text = page.extract_text(extraction_mode='layout')
    if not text.strip():
        text = page.extract_text()
    return _normalize_radicals(text)


def _pdf_layout(pdf):
    with pdf.open('rb') as stream:
        return [_page_text(page) for page in PdfReader(stream).pages]


def _is_verification(pages):
    return bool(pages and VERIFICATION_HEADER.search('\n'.join(pages[0].splitlines()[:12])))


def _name_from_images(pdf):
    pages = read_invoice_images(pdf)
    if not _is_verification(pages):
        raise ValueError('图片中未识别到查验抬头')
    lines = [
        re.sub(r'\s+', '', line)
        for page in pages for line in page.splitlines()
    ]
    text = '\n'.join(lines)
    amount = SMALL_AMOUNT.search(text)
    if not amount:
        raise ValueError('图片中未识别到小写金额')
    area = re.split(r'^开票人', text[amount.end():], maxsplit=1, flags=re.M)
    if len(area) != 2:
        raise ValueError('图片中未识别到备注栏结束位置')
    note = re.search(r'^(?:备注|注)[:：]?([^\n]*)(?:\n(.*))?$', area[0].strip(), re.M | re.S)
    if not note:
        raise ValueError('图片中未识别到备注栏')
    remark = '\n'.join((note[1], note[2] or ''))
    return _name_from_fields(remark, _amount_value(amount))


def _invoice_details(pdf):
    pages = _pdf_layout(pdf)
    text = '\n'.join(pages)
    if _is_verification(pages):
        return _name_from_text(text), True
    if not text.strip():
        return _name_from_images(pdf), True
    return _name_from_text(pages[-1]), False


def invoice_name(pdf):
    stem, verification = _invoice_details(pdf)
    return stem + '查验' if verification else stem


def verification_name(pdf):
    """源发票对应查验件的文件名主干：备注（小写金额）查验。"""
    stem, _ = _invoice_details(Path(pdf))
    return stem + '查验'


def plan_invoices(paths):
    groups = defaultdict(list)
    errors = []
    verified = []
    for path in sorted(set(map(Path, paths))):
        suffix = path.suffix.lower()
        if suffix not in {'.pdf', '.ofd', '.xml'}:
            continue
        stem = None
        if suffix == '.pdf':
            try:
                stem, verification = _invoice_details(path)
                if verification:
                    verified.append((path, stem))
                    continue
            except Exception as exc:
                errors.append(f'{path.name}：{exc}')
                continue
        number = next((part for part in path.stem.split('_') if part.isdecimal()), None)
        if number:
            groups[number].append((path, stem))
        else:
            errors.append(f'{path.name}：缺少发票号')
    plans = []
    names = set()
    for number, inputs in groups.items():
        files = [path for path, _ in inputs]
        types = [path.suffix.lower() for path in files]
        try:
            if '.pdf' not in types or len(set(types)) != len(types):
                raise ValueError('缺少 PDF 或同一格式有多份文件')
            stem = inputs[types.index('.pdf')][1]
            if stem.casefold() in names:
                stem += f'_{number}'
            names.add(stem.casefold())
            plans.append([(path, stem + path.suffix) for path in files])
        except Exception as exc:
            errors.append(f'{number}：{exc}')
    for path, base in verified:
        stem = base + '查验'
        sequence = 2
        while stem.casefold() in names:
            stem = f'{base}查验_{sequence}'
            sequence += 1
        names.add(stem.casefold())
        plans.append([(path, stem + path.suffix)])
    return plans, errors


def export_group(group, directory):
    created = []
    try:
        for source, name in group:
            dest = Path(directory) / name
            with source.open('rb') as reader, dest.open('xb') as writer:
                created.append(dest)
                shutil.copyfileobj(reader, writer)
    except OSError:
        for path in created:
            path.unlink(missing_ok=True)
        raise
