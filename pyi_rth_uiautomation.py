# -*- coding: utf-8 -*-
"""Runtime hook do PyInstaller: garante a typelib do UIAutomationClient."""
try:
    import comtypes.client

    comtypes.client.GetModule("UIAutomationCore.dll")
except Exception:
    pass
