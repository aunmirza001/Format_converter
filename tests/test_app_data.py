import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from format_converter.app_data import app_data_directory


class AppDataTests(unittest.TestCase):
    def test_uses_local_app_data_and_creates_its_directory(self) -> None:
        with TemporaryDirectory() as temp_dir:
            with patch.dict(os.environ, {"LOCALAPPDATA": temp_dir}):
                directory = app_data_directory()

            self.assertEqual(directory, Path(temp_dir) / "FormatConverter")
            self.assertTrue(directory.is_dir())


if __name__ == "__main__":
    unittest.main()
