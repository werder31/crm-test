import unittest

from flask import session

from app import app, get_post_save_redirect, get_scoped_flashed_messages, normalize_redirect_target


class PostSaveRedirectTests(unittest.TestCase):
    def test_uses_saved_return_target_when_available(self):
        with app.test_request_context('/products/create', base_url='http://localhost'):
            session['return_to'] = '/products'
            self.assertEqual(
                get_post_save_redirect('/products/list'),
                '/products?post_save_close=1&post_save_success=1&post_save_return_to=%2Fproducts'
            )

    def test_falls_back_to_default_target_when_session_is_empty(self):
        with app.test_request_context('/products/create', base_url='http://localhost'):
            session.pop('return_to', None)
            self.assertEqual(
                get_post_save_redirect('/products/list'),
                '/products/list?post_save_close=1&post_save_success=1&post_save_return_to=%2Fproducts%2Flist'
            )

    def test_falls_back_to_default_target_when_return_target_is_contract_create(self):
        with app.test_request_context('/panel3/contracts/new', base_url='http://localhost'):
            session['return_to'] = '/panel3/contracts/new'
            self.assertEqual(
                get_post_save_redirect('/panel3'),
                '/panel3?post_save_close=1&post_save_success=1&post_save_return_to=%2Fpanel3'
            )

    def test_rejects_external_targets(self):
        with app.test_request_context('/products/create', base_url='http://localhost'):
            self.assertIsNone(normalize_redirect_target('https://evil.example.com/phish'))

    def test_strip_post_save_query_params_from_redirect_targets(self):
        with app.test_request_context('/products/create', base_url='http://localhost'):
            self.assertEqual(
                normalize_redirect_target('/products?view=table&post_save_close=1&post_save_success=1&post_save_return_to=%2Fproducts%3Fview%3Dtable'),
                '/products?view=table'
            )

    def test_suppresses_success_flash_on_post_save_success_pages(self):
        with app.test_request_context('/panel1?view=table&post_save_success=1', base_url='http://localhost'):
            session['_scoped_flash_messages'] = {
                'panel1': [('success', 'Тікет успішно створено.'), ('warning', 'Перевірте дані.')]
            }
            session.modified = True
            self.assertEqual(
                get_scoped_flashed_messages(with_categories=True),
                [('warning', 'Перевірте дані.')]
            )

    def test_keeps_success_flash_when_post_save_success_is_not_present(self):
        with app.test_request_context('/panel1?view=table', base_url='http://localhost'):
            session['_scoped_flash_messages'] = {
                'panel1': [('success', 'Тікет успішно створено.')]
            }
            session.modified = True
            self.assertEqual(
                get_scoped_flashed_messages(with_categories=True),
                [('success', 'Тікет успішно створено.')]
            )


if __name__ == '__main__':
    unittest.main()
