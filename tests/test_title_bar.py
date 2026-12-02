import ctypes
import sys
import unittest
from unittest.mock import Mock, patch

from ui_theme import apply_light_title_bar


class TitleBarTests(unittest.TestCase):
    def test_non_windows_keeps_native_chrome(self):
        with patch.object(sys, "platform", "linux"):
            self.assertFalse(apply_light_title_bar(123))

    @unittest.skipUnless(sys.platform == "win32", "Windows DWM API")
    def test_light_caption_attributes_are_sent(self):
        calls = []

        def set_attribute(hwnd, attribute, pointer, size):
            calls.append((attribute, ctypes.cast(pointer, ctypes.POINTER(ctypes.c_uint32)).contents.value))
            return 0

        dll = Mock(DwmSetWindowAttribute=Mock(side_effect=set_attribute))
        with patch("ui_theme.ctypes.WinDLL", return_value=dll):
            self.assertTrue(apply_light_title_bar(123))
        self.assertIn((20, 0), calls)
        if sys.getwindowsversion().build >= 22000:
            self.assertIn((35, 0xF7F7F7), calls)
            self.assertIn((36, 0x1C1C1C), calls)
