# -*- coding: utf-8 -*-
"""
Registers or unregisters TafqeetOffice Addin for Microsoft Word and Excel
in Current User (HKCU) registry without needing Administrator rights.
"""

import os
import sys
import winreg
from pathlib import Path

ADDIN_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DLL_PATH = ADDIN_DIR / "bin" / "TafqeetOffice-v21.dll"

WORD_CLSID = "{41FA6055-6E54-4632-B833-8C2652A1DC11}"
WORD_PROGID = "TafqeetPro.WordAddin"

EXCEL_CLSID = "{89CB4012-7F32-4821-A954-4E38129C2B54}"
EXCEL_PROGID = "TafqeetPro.ExcelAddin"
POWERPOINT_CLSID = "{D8AA8170-A82B-44F3-8F44-3E2B7F30F021}"
POWERPOINT_PROGID = "TafqeetPro.PowerPointAddin"


def register_clsid(clsid: str, prog_id: str, class_name: str, codebase_path: str):
    # HKCU\Software\Classes\<ProgId>
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{prog_id}") as k:
        winreg.SetValue(k, "", winreg.REG_SZ, class_name)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{prog_id}\CLSID") as k:
        winreg.SetValue(k, "", winreg.REG_SZ, clsid)

    # HKCU\Software\Classes\CLSID\<CLSID>
    clsid_path = rf"Software\Classes\CLSID\{clsid}"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, clsid_path) as k:
        winreg.SetValue(k, "", winreg.REG_SZ, class_name)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{clsid_path}\ProgId") as k:
        winreg.SetValue(k, "", winreg.REG_SZ, prog_id)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{clsid_path}\InprocServer32") as k:
        winreg.SetValue(k, "", winreg.REG_SZ, "mscoree.dll")
        winreg.SetValueEx(k, "ThreadingModel", 0, winreg.REG_SZ, "Both")
        winreg.SetValueEx(k, "Class", 0, winreg.REG_SZ, class_name)
        winreg.SetValueEx(k, "Assembly", 0, winreg.REG_SZ, "TafqeetOffice, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null")
        winreg.SetValueEx(k, "RuntimeVersion", 0, winreg.REG_SZ, "v4.0.30319")
        winreg.SetValueEx(k, "CodeBase", 0, winreg.REG_SZ, codebase_path)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{clsid_path}\InprocServer32\2.0.0.0") as k:
        winreg.SetValueEx(k, "Class", 0, winreg.REG_SZ, class_name)
        winreg.SetValueEx(k, "Assembly", 0, winreg.REG_SZ, "TafqeetOffice, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null")
        winreg.SetValueEx(k, "RuntimeVersion", 0, winreg.REG_SZ, "v4.0.30319")
        winreg.SetValueEx(k, "CodeBase", 0, winreg.REG_SZ, codebase_path)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{clsid_path}\Implemented Categories\{{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}}"):
        pass


def register_office_addin(app_name: str, prog_id: str, friendly_name: str, description: str):
    # HKCU\Software\Microsoft\Office\<App>\Addins\<ProgId>
    addin_key_path = rf"Software\Microsoft\Office\{app_name}\Addins\{prog_id}"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, addin_key_path) as k:
        winreg.SetValueEx(k, "FriendlyName", 0, winreg.REG_SZ, friendly_name)
        winreg.SetValueEx(k, "Description", 0, winreg.REG_SZ, description)
        winreg.SetValueEx(k, "LoadBehavior", 0, winreg.REG_DWORD, 3)  # Load at startup
        winreg.SetValueEx(k, "CommandLineSafe", 0, winreg.REG_DWORD, 0)


def unregister_clsid(clsid: str, prog_id: str):
    def del_key_tree(root, subkey):
        try:
            with winreg.OpenKey(root, subkey) as k:
                subkeys = []
                while True:
                    try:
                        subkeys.append(winreg.EnumKey(k, 0))
                    except OSError:
                        break
                for sk in subkeys:
                    del_key_tree(root, f"{subkey}\\{sk}")
            winreg.DeleteKey(root, subkey)
        except OSError:
            pass

    del_key_tree(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{prog_id}")
    del_key_tree(winreg.HKEY_CURRENT_USER, rf"Software\Classes\CLSID\{clsid}")


def unregister_office_addin(app_name: str, prog_id: str):
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, rf"Software\Microsoft\Office\{app_name}\Addins\{prog_id}")
    except OSError:
        pass


def register_all():
    if not DLL_PATH.is_file():
        raise FileNotFoundError(f"ملف إضافة Office غير موجود: {DLL_PATH}")
    codebase = str(DLL_PATH.resolve())
    print(f"Registering COM classes for {DLL_PATH}...")
    register_clsid(WORD_CLSID, WORD_PROGID, "TafqeetOffice.WordAddin", codebase)
    register_clsid(EXCEL_CLSID, EXCEL_PROGID, "TafqeetOffice.ExcelAddin", codebase)
    register_clsid(POWERPOINT_CLSID, POWERPOINT_PROGID, "TafqeetOffice.PowerPointAddin", codebase)

    print("Registering Microsoft Word Add-in...")
    register_office_addin("Word", WORD_PROGID, "TafqeetPro Word Addin", "إضافة التفقيط المالي الذكي لبرنامج Word")

    print("Registering Microsoft Excel Add-in...")
    register_office_addin("Excel", EXCEL_PROGID, "TafqeetPro Excel Addin", "إضافة التفقيط المالي الذكي لبرنامج Excel")
    register_office_addin("PowerPoint", POWERPOINT_PROGID, "TafqeetPro PowerPoint Addin", "إضافة التفقيط المالي لبرنامج PowerPoint")

    print("SUCCESS: TafqeetPro Office Add-ins registered successfully in HKCU!")


def addin_status(app_name: str, prog_id: str, clsid: str):
    """Return (registered, detail); registry alone cannot prove Office loaded it."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\Microsoft\Office\{app_name}\Addins\{prog_id}") as key:
            behavior = winreg.QueryValueEx(key, "LoadBehavior")[0]
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\CLSID\{clsid}\InprocServer32") as key:
            codebase = winreg.QueryValueEx(key, "CodeBase")[0]
        if not Path(codebase).is_file():
            return False, "مسار الإضافة المسجل غير موجود"
        if behavior != 3:
            return False, f"عطّل Office تحميل الإضافة (LoadBehavior={behavior})"
        return True, "مسجلة؛ أعد فتح Office لتأكيد التحميل"
    except OSError:
        return False, "غير مسجلة"


def unregister_all():
    print("Unregistering Word Add-in...")
    unregister_office_addin("Word", WORD_PROGID)
    unregister_clsid(WORD_CLSID, WORD_PROGID)

    print("Unregistering Excel Add-in...")
    unregister_office_addin("Excel", EXCEL_PROGID)
    unregister_clsid(EXCEL_CLSID, EXCEL_PROGID)
    unregister_office_addin("PowerPoint", POWERPOINT_PROGID)
    unregister_clsid(POWERPOINT_CLSID, POWERPOINT_PROGID)

    print("SUCCESS: TafqeetPro Office Add-ins unregistered successfully.")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "/u":
        unregister_all()
    else:
        register_all()
