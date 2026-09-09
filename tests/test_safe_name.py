import unittest

import script


class SafeNameTests(unittest.TestCase):
    def test_truncates_long_windows_unsafe_names(self):
        name = (
            "This CCTV footage shows a man selecting merchandise inside the store, "
            "concealing the items in his pants, and leaving without paying. "
            "This video is shared for awareness, retail security, and loss prevention purposes."
        )

        safe = script._safe_name(name)

        self.assertIn("This CCTV footage", safe)
        self.assertTrue(len(safe) <= 180)
        self.assertNotIn("/", safe)
        self.assertNotIn("\\", safe)
        self.assertNotIn(":", safe)
        self.assertNotIn("*", safe)
        self.assertNotIn("?", safe)
        self.assertNotIn("\"", safe)
        self.assertNotIn("<", safe)
        self.assertNotIn(">", safe)
        self.assertNotIn("|", safe)


if __name__ == "__main__":
    unittest.main()
