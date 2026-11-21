"""Guards the path-based navigation contract.

Navigation lives in the URL pathname (st.navigation), so every tab needs exactly one
clean, flat, lowercase path and matching renderer/icon entries. If a tab is added or
renamed without a path, the tab silently becomes unreachable by URL.
"""
import unittest

import app


class NavigationPathsTest(unittest.TestCase):
    def test_every_page_has_one_url_path(self) -> None:
        self.assertEqual(set(app.PAGE_URL_PATHS), set(app.PAGES))

    def test_url_paths_are_unique_flat_and_lowercase(self) -> None:
        paths = list(app.PAGE_URL_PATHS.values())
        self.assertEqual(len(paths), len(set(paths)), "URL paths must be unique")
        for path in paths:
            self.assertNotIn("/", path)
            self.assertEqual(path, path.lower())

    def test_paths_carry_no_query_parameters(self) -> None:
        for path in app.PAGE_URL_PATHS.values():
            self.assertNotIn("?", path)
            self.assertNotIn("=", path)

    def test_every_page_is_renderable_and_has_an_icon(self) -> None:
        self.assertEqual(set(app.RENDERERS), set(app.PAGES))
        self.assertEqual(set(app.PAGE_ICONS), set(app.PAGES))


if __name__ == "__main__":
    unittest.main()
