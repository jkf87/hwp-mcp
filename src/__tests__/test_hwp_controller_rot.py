#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Tests for attaching to running Hangul instances through the Running Object Table.
"""

from unittest.mock import patch, MagicMock

import pytest

pytest.importorskip("win32com", reason="HwpController requires pywin32 (Windows)")

from src.tools.hwp_controller import HwpController


def _rot_entry(name, hwnd, path):
    return {"name": name, "hwp": MagicMock(name=name), "hwnd": hwnd, "path": path}


class TestRotAttach:
    def test_connect_prefers_running_instance_with_document(self):
        blank = _rot_entry("!HwpObject.130.2", 200, "")
        report = _rot_entry("!HwpObject.130.1", 100, r"C:\docs\report.hwpx")
        with patch.object(HwpController, "_rot_hwp_objects", return_value=[blank, report]), \
                patch("win32com.client.GetActiveObject") as gao, \
                patch("win32com.client.Dispatch") as dispatch:
            c = HwpController()
            assert c.connect(register_security_module=False)
        assert c.hwp is report["hwp"]
        gao.assert_not_called()
        dispatch.assert_not_called()

    def test_connect_falls_back_to_dispatch_without_running_instance(self):
        with patch.object(HwpController, "_rot_hwp_objects", return_value=[]), \
                patch("win32com.client.GetActiveObject", side_effect=Exception("none")), \
                patch("win32com.client.Dispatch") as dispatch:
            c = HwpController()
            assert c.connect(register_security_module=False)
        assert c.hwp is dispatch.return_value

    def test_connect_to_instance_uses_rot_without_foreground(self):
        target = _rot_entry("!HwpObject.130.1", 100, r"C:\docs\report.hwpx")
        with patch.object(HwpController, "_rot_hwp_objects", return_value=[target]), \
                patch("win32gui.GetWindowText", return_value="report - 한글"), \
                patch("win32gui.SetForegroundWindow") as fg:
            ok, msg = HwpController().connect_to_hwp_instance(100)
        assert ok
        assert "report.hwpx" in msg
        fg.assert_not_called()

    def test_instances_include_hangul_2024_window_class(self):
        def fake_enum(cb, results):
            cb(100, results)
            cb(300, results)

        classes = {100: "HwndWrapper[hwp.exe;;0000]", 300: "Notepad"}
        with patch.object(HwpController, "_rot_hwp_objects", return_value=[]), \
                patch("win32gui.EnumWindows", side_effect=fake_enum), \
                patch("win32gui.GetClassName", side_effect=lambda h: classes[h]), \
                patch("win32gui.GetWindowText", return_value="report - 한글"):
            ok, inst = HwpController().get_all_hwp_instances()
        assert ok
        assert [i["hwnd"] for i in inst] == [100]
