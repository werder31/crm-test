import unittest

from app import build_document_export_workbook


class DocumentExportWorkbookTests(unittest.TestCase):
    def test_build_document_export_workbook_contains_invoice_and_items(self):
        document = {
            'doc_type': 'invoice',
            'doc_number': 'INV-1001',
            'company_name': 'Test Company',
            'status': 'Draft',
            'total_amount': 200.0,
            'currency': 'UAH',
            'due_date': '2026-05-31',
            'notes': 'Test note',
        }
        items = [
            {
                'product_name': 'Test Product',
                'quantity': 2,
                'unit_price': 100,
                'line_total': 200,
                'notes': 'Main line',
            }
        ]

        workbook = build_document_export_workbook(document, items)
        ws = workbook.active

        self.assertEqual(ws['A1'].value, 'Тип документа')
        self.assertEqual(ws['B1'].value, 'invoice')
        self.assertEqual(ws['A2'].value, 'Номер документа')
        self.assertEqual(ws['B2'].value, 'INV-1001')
        self.assertEqual(ws['A3'].value, 'Компанія')
        self.assertEqual(ws['B3'].value, 'Test Company')
        self.assertEqual(ws['A8'].value, 'Товар')
        self.assertEqual(ws['B8'].value, 'Кількість')
        self.assertEqual(ws['A9'].value, 'Test Product')
        self.assertEqual(ws['B9'].value, 2)
        self.assertEqual(ws['D9'].value, 200)
        self.assertEqual(ws['A12'].value, 'Загальна сума')
        self.assertEqual(ws['B12'].value, 200.0)


if __name__ == '__main__':
    unittest.main()
