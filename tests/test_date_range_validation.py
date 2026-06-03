import unittest
from unittest.mock import patch

import app as app_module
from app import validate_date_range


class DateRangeValidationTests(unittest.TestCase):
    def test_validate_date_range_accepts_valid_order(self):
        self.assertTrue(validate_date_range('2026-05-01', '2026-05-31'))

    def test_validate_date_range_rejects_start_after_end(self):
        self.assertFalse(validate_date_range('2026-06-01', '2026-05-31'))

    def test_validate_date_range_allows_missing_values(self):
        self.assertTrue(validate_date_range(None, '2026-05-31'))
        self.assertTrue(validate_date_range('2026-05-01', None))

    def test_inventory_receipt_rejects_manufacture_after_expiry(self):
        client = app_module.app.test_client()

        with client.session_transaction() as session:
            session['user_id'] = 1

        cursor = {'executed': []}

        class FakeCursor:
            def __init__(self, dictionary=False):
                self.dictionary = dictionary
                self.lastrowid = 1

            def execute(self, *args, **kwargs):
                cursor['executed'].append((args, kwargs))

            def fetchall(self):
                return []

            def fetchone(self):
                return None

            def close(self):
                return None

        class FakeConnection:
            def cursor(self, dictionary=False):
                return FakeCursor(dictionary=dictionary)

            def commit(self):
                return None

            def rollback(self):
                return None

            def close(self):
                return None

        with patch.object(app_module, 'get_db_connection', return_value=FakeConnection()):
            response = client.post(
                '/inventory/receipt',
                data={
                    'product_id': '1',
                    'warehouse_id': '1',
                    'lot_number': 'LOT-001',
                    'quantity': '5',
                    'manufacture_date': '2026-06-10',
                    'expiry_date': '2026-06-01',
                },
                follow_redirects=False,
            )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response.headers.get('Location'), '/inventory/receipt')
        self.assertEqual(cursor['executed'], [])


if __name__ == '__main__':
    unittest.main()
