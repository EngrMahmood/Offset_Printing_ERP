from django.test import SimpleTestCase

from planning.po_extractor import _backfill_remarks_from_table_rows, _split_job_name_and_remarks


class PoRemarksTests(SimpleTestCase):
    def test_description_cell_with_a_line_break_still_gives_the_remarks(self):
        cell = 'SKU-A / SKU-A / MATERIAL : TEFFETA SIZE 50/70CM / Remarks: Material\nWO item'
        self.assertEqual(
            _split_job_name_and_remarks(cell),
            ('SKU-A', 'MATERIAL : TEFFETA SIZE 50/70CM / Remarks: Material WO item'),
        )

    def test_remarks_are_filled_from_the_table_when_a_text_fallback_built_the_items(self):
        # A fallback parser (used when a row is split across two pages) returns items without remarks.
        items = [{'sku': 'SKU-A', 'remarks': ''}, {'sku': 'SKU-B', 'remarks': ''}, {'sku': 'SKU-A', 'remarks': ''}]
        rows = [
            ['1', 'SKU-A / SKU-A / MATERIAL : TAFFETA / Remarks: Material WO item', 'None', 'None'],
            ['None', 'SKU-A', 'Dec 04, 2026', '10.0 PIECE'],
            ['2', 'SKU-B / SKU-B / MATERIAL : PAPER', 'None', 'None'],
            ['3', 'SKU-A / SKU-A / MATERIAL : SATIN', 'None', 'None'],
        ]
        _backfill_remarks_from_table_rows(items, rows)
        self.assertEqual([i['remarks'] for i in items], [
            'MATERIAL : TAFFETA / Remarks: Material WO item', 'MATERIAL : PAPER', 'MATERIAL : SATIN',
        ])

    def test_table_description_replaces_a_wrong_guess_from_the_page_text(self):
        # Row split across pages: the fallback took the buyer's address printed above it as the remark.
        items = [{'sku': 'SKU-A', 'remarks': '160-Z-63, SITE, Super Highway, Karachi, Pakistan'}]
        _backfill_remarks_from_table_rows(items, [['8', 'SKU-A / SKU-A / MATERIAL : TAFFETA / Remarks: Material WO item']])
        self.assertEqual(items[0]['remarks'], 'MATERIAL : TAFFETA / Remarks: Material WO item')

    def test_items_without_a_table_row_keep_what_they_have(self):
        items = [{'sku': 'SKU-Z', 'remarks': 'kept'}]
        _backfill_remarks_from_table_rows(items, [['1', 'SKU-A / SKU-A / MATERIAL : X']])
        self.assertEqual(items[0]['remarks'], 'kept')
