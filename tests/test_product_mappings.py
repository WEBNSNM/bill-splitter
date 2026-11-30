from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from bill_splitter.reconcile import Line, Reconciliation, Source


class ProductMappingTests(unittest.TestCase):
    def test_global_mapping_takes_priority_for_every_supplier(self):
        day = date(2026, 11, 30)

        def line(row, school, name):
            return Line(row, day, school, name, Decimal('1'), '袋', Decimal('2'), '')

        def source(*lines):
            return Source(Path('synthetic.xlsx'), 'Sheet', (), list(lines), '')

        sales = source(line(2, '甲学校', '采购商品'), line(3, '甲学校', '指定销售商品'),
                       line(4, '乙学校', '指定销售商品'), line(5, '甲学校', '雪梨'),
                       line(6, '甲学校', '旧别名'))
        suppliers = [('甲', source(line(2, '甲学校', '采购商品'), line(3, '甲学校', '雪梨'))),
                     ('乙', source(line(2, '乙学校', '采购商品')))]
        aliases = {'甲': {'products': {'采购商品': '旧别名'}}}
        review = Reconciliation(sales, suppliers, 0, aliases,
                                product_mappings={'采购商品': ('采购商品', '指定销售商品')})
        self.assertEqual(review.matches, {(0, 2): 3, (0, 3): 5, (1, 2): 4})
        self.assertIn('全局商品名称对应', review.candidates[(0, 2)][0].reason)

        missing = Reconciliation(sales, suppliers, 0, aliases,
                                 product_mappings={'采购商品': ('采购商品', '已下架商品')})
        self.assertEqual(missing.candidates[(0, 2)], [])
        self.assertEqual(missing.reasons[(0, 2)], '无候选')

    def test_import_and_local_persistence(self):
        from bill_splitter.reconcile import load_product_mappings, read_product_mappings, save_aliases

        with TemporaryDirectory() as directory:
            source = Path(directory) / 'sample.xlsx'
            saved = Path(directory) / 'mappings.json'
            workbook = Workbook()
            workbook.active.append(['采购名称', '销售名称'])
            workbook.active.append([' 食品 A ', '食品Ａ 大包装'])
            workbook.save(source)
            mappings = read_product_mappings(source)
            self.assertEqual(mappings, {'食品a': ('食品 A', '食品Ａ 大包装')})
            self.assertEqual(load_product_mappings(saved), {})
            save_aliases(saved, mappings)
            self.assertEqual(load_product_mappings(saved), mappings)

            workbook.active.append(['食品Ａ', '另一款食品'])
            workbook.save(source)
            workbook.close()
            with self.assertRaisesRegex(ValueError, '第 3 行'):
                read_product_mappings(source)
            self.assertEqual(load_product_mappings(saved), mappings)
