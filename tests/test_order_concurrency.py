import unittest
from datetime import datetime, timedelta, timezone

from app import has_order_update_conflict, has_update_conflict, serialize_order_updated_at


class OrderConcurrencyTests(unittest.TestCase):
    def test_serialize_order_updated_at_returns_isoformat(self):
        timestamp = datetime(2026, 5, 24, 10, 30, 45)

        self.assertEqual(serialize_order_updated_at(timestamp), '2026-05-24T10:30:45')

    def test_has_order_update_conflict_detects_stale_updates(self):
        current = datetime(2026, 5, 24, 10, 30, 45)

        self.assertTrue(has_order_update_conflict(current, '2026-05-24T10:29:00'))
        self.assertFalse(has_order_update_conflict(current, '2026-05-24T10:30:45'))

    def test_has_order_update_conflict_rejects_missing_expected_value(self):
        current = datetime(2026, 5, 24, 10, 30, 45)

        self.assertTrue(has_order_update_conflict(current, ''))

    def test_has_update_conflict_ignores_microseconds_and_timezone_offsets(self):
        current = datetime(2026, 5, 24, 12, 30, 45, 123456, tzinfo=timezone(timedelta(hours=2)))

        self.assertFalse(has_update_conflict(current, '2026-05-24T10:30:45'))
        self.assertFalse(has_update_conflict(current, '2026-05-24T10:30:45+00:00'))


if __name__ == '__main__':
    unittest.main()
