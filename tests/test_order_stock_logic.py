import unittest
from unittest.mock import patch

import app as app_module
from app import build_order_transfer_plan, calculate_available_quantity


class OrderStockLogicTests(unittest.TestCase):
    def test_calculate_available_quantity_respects_reserved_stock(self):
        rows = [
            {'quantity': 20, 'reserved_quantity': 5},
            {'quantity': 8, 'reserved_quantity': 3},
        ]

        self.assertEqual(calculate_available_quantity(rows), 20)

    def test_build_order_transfer_plan_moves_needed_quantity_to_target_warehouse(self):
        rows = [
            {'warehouse_id': 1, 'batch_id': 101, 'quantity': 3, 'reserved_quantity': 0, 'expiry_date': '2026-01-01'},
            {'warehouse_id': 2, 'batch_id': 202, 'quantity': 12, 'reserved_quantity': 0, 'expiry_date': '2026-02-01'},
        ]

        actions, target_warehouse_id, error = build_order_transfer_plan(rows, 7, target_warehouse_id=1)

        self.assertIsNone(error)
        self.assertEqual(target_warehouse_id, 1)
        self.assertEqual(len(actions), 1)
        self.assertEqual(actions[0]['from_warehouse_id'], 2)
        self.assertEqual(actions[0]['to_warehouse_id'], 1)
        self.assertEqual(actions[0]['batch_id'], 202)
        self.assertEqual(actions[0]['quantity'], 4)

    def test_build_order_transfer_plan_fails_when_total_stock_is_insufficient(self):
        rows = [
            {'warehouse_id': 1, 'batch_id': 101, 'quantity': 2, 'reserved_quantity': 0, 'expiry_date': '2026-01-01'},
            {'warehouse_id': 2, 'batch_id': 202, 'quantity': 1.5, 'reserved_quantity': 0, 'expiry_date': '2026-02-01'},
        ]

        actions, target_warehouse_id, error = build_order_transfer_plan(rows, 5)

        self.assertIsNone(actions)
        self.assertIsNone(target_warehouse_id)
        self.assertEqual(error, 'Недостатньо товару на складах.')

    def test_build_order_transfer_plan_uses_full_source_quantity_even_when_reserved(self):
        rows = [
            {'warehouse_id': 1, 'batch_id': 101, 'quantity': 1000, 'reserved_quantity': 0, 'expiry_date': '2026-01-01'},
            {'warehouse_id': 2, 'batch_id': 202, 'quantity': 10, 'reserved_quantity': 9.97, 'expiry_date': '2026-02-01'},
        ]

        actions, target_warehouse_id, error = build_order_transfer_plan(rows, 1010)

        self.assertIsNone(error)
        self.assertEqual(target_warehouse_id, 1)
        self.assertEqual(len(actions), 1)
        self.assertEqual(actions[0]['quantity'], 10)
        self.assertEqual(actions[0]['reserved_quantity'], 9.97)

    def test_build_order_transfer_plan_uses_total_quantity_for_target_warehouse(self):
        rows = [
            {'warehouse_id': 1, 'batch_id': 101, 'quantity': 1000, 'reserved_quantity': 0, 'expiry_date': '2026-01-01'},
            {'warehouse_id': 1, 'batch_id': 102, 'quantity': 20, 'reserved_quantity': 0, 'expiry_date': '2026-03-01'},
            {'warehouse_id': 2, 'batch_id': 202, 'quantity': 10, 'reserved_quantity': 0, 'expiry_date': '2026-02-01'},
        ]

        actions, target_warehouse_id, error = build_order_transfer_plan(rows, 1010)

        self.assertIsNone(error)
        self.assertEqual(target_warehouse_id, 1)
        self.assertEqual(actions, [])

    def test_orders_new_renders_insufficient_stock_alert(self):
        class FakeCursor:
            def __init__(self, dictionary=False):
                self.lastrowid = 1

            def execute(self, *args, **kwargs):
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

        client = app_module.app.test_client()
        with client.session_transaction() as session:
            session['user_id'] = 1
            session['role'] = 'user'

        with patch.object(app_module, 'ensure_pharma_order_tables_exist', lambda: None), \
             patch.object(app_module, 'ensure_pharma_documents_tables_exist', lambda: None), \
             patch.object(app_module, 'get_order_form_context', return_value=([], [], [], {})), \
             patch.object(app_module, 'fetch_available_stock_rows', return_value=[]), \
             patch.object(app_module, 'build_order_transfer_plan', return_value=(None, None, 'Недостатньо товару на складах.')), \
             patch.object(app_module, 'get_db_connection', return_value=FakeConnection()):
            response = client.post(
                '/orders/new',
                data={
                    'company_id': '1',
                    'notes': 'test',
                    'product_1': '1',
                    'quantity_1': '5',
                    'price_1': '10',
                },
                follow_redirects=True,
            )

        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn('Недостатньо товару на складах.', html)
        self.assertIn('alert-danger', html)


if __name__ == '__main__':
    unittest.main()
