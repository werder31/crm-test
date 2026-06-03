import unittest

from app import extract_contract_preview_from_pdf, parse_contract_text_to_preview


class ContractImportParserTests(unittest.TestCase):
    def test_parse_contract_text_to_preview_extracts_core_fields(self):
        text = """
        Договір постачання
        Постачальник: ТОВ "Альфа"
        Телефон: +380 67 123 4567
        Email: info@alpha.ua
        Відповідальна особа: Іван Петров
        Дата укладання: 01.03.2024
        Термін дії: 01.03.2024 - 31.03.2025
        Примітки: Партнерство на рік
        """

        preview = parse_contract_text_to_preview(text)

        self.assertEqual(preview['company_name'], 'ТОВ "Альфа"')
        self.assertEqual(preview['contract_type'], 'Договір постачання')
        self.assertEqual(preview['start_date'], '2024-03-01')
        self.assertEqual(preview['end_date'], '2025-03-31')
        self.assertEqual(preview['responsible_person'], 'Іван Петров')
        self.assertEqual(preview['contact_info'], '+380 67 123 4567; info@alpha.ua')
        self.assertIn('Партнерство на рік', preview['notes'])

    def test_extract_contract_preview_from_pdf_handles_real_sample(self):
        preview = extract_contract_preview_from_pdf('test_scan.pdf')

        self.assertEqual(preview['contract_type'], 'ДОГОВОР ПРО НАДАННЯ ПОСЛУГ')
        self.assertEqual(preview['company_name'], 'ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ «АУРОВІЛЬ»')
        self.assertEqual(preview['start_date'], '2019-05-24')
        self.assertEqual(preview['end_date'], '2019-12-31')
        self.assertIn('Ольга', preview['responsible_person'])
        self.assertIn('057-732-74-29', preview['contact_info'])


if __name__ == '__main__':
    unittest.main()
