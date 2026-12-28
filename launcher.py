#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
HisobFaktura2ProductList — kichik ishga tushiruvchi (launcher).

Har safar ishga tushganda GitHub'dagi eng so'nggi hisobfaktura_core.py
faylini yuklab olishga harakat qiladi (4 soniya ichida). Muvaffaqiyatli
bo'lsa — o'sha eng yangi versiyani ishga tushiradi va keshga saqlaydi.
Internet bo'lmasa yoki server javob bermasa:
  1) avval yuklab olingan (keshdagi) nusxa ishlatiladi,
  2) u ham bo'lmasa, dastur ichiga o'ralgan zaxira nusxa ishlatiladi.
Shu tufayli dastur HECH QACHON butunlay ishlamay qolmaydi, lekin internet
bor joyda doim eng so'nggi tuzatishlar bilan ochiladi — foydalanuvchi
faylni qayta yuklab olishi shart emas.
"""
import os
import sys
import types
import tempfile
import urllib.request

# ASOSIY manba: raw.githubusercontent.com — CDN, so'rovlar soni cheklanmagan.
# Yangi push'dan keyin bir necha daqiqa kechikishi mumkin, lekin bu muhim emas.
RAW_URL = (
    "https://raw.githubusercontent.com/linverno-tm/"
    "hisobfaktura-to-productlist/main/hisobfaktura_core.py"
)
# ZAXIRA manba: GitHub API — kechikishsiz, lekin avtorizatsiyasiz so'rovlar
# soati 60 tagacha cheklangan (bir IP dan). Shuning uchun faqat RAW ishlamay
# qolganda ishlatiladi.
API_URL = (
    "https://api.github.com/repos/linverno-tm/"
    "hisobfaktura-to-productlist/contents/hisobfaktura_core.py?ref=main"
)
APP_DIR_NAME = "HisobFaktura2ProductList"
FETCH_TIMEOUT = 4  # soniya


def _cache_dir():
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    d = os.path.join(base, APP_DIR_NAME)
    os.makedirs(d, exist_ok=True)
    return d


def _bundled_fallback_path():
    # PyInstaller --add-data bilan .exe ichiga qo'shilgan zaxira nusxa
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "hisobfaktura_core.py")


def _load_from_url():
    errors = []
    for url, headers in (
        (RAW_URL, {"User-Agent": "HisobFaktura2ProductList"}),
        (API_URL, {"Accept": "application/vnd.github.raw", "User-Agent": "HisobFaktura2ProductList"}),
    ):
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=FETCH_TIMEOUT) as resp:
                data = resp.read()
            text = data.decode("utf-8")
            if "class App" not in text or "def main" not in text:
                raise ValueError("yuklab olingan fayl noto'g'ri ko'rinadi")
            return text
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{url}: {exc}")
    raise RuntimeError("; ".join(errors))


def _read_text(path):
    try:
        with open(path, encoding="utf-8") as f:
            return f.read()
    except OSError:
        return None


def _save_cache(path, source):
    """Avval vaqtinchalik faylga yozadi: yozish yarmida uzilsa, keshda
    chala fayl qolmaydi."""
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8", newline="\n") as f:
            f.write(source)
        os.replace(tmp, path)
    except OSError:
        pass


def _exec_module(source):
    module = types.ModuleType("hisobfaktura_core")
    module.__file__ = "hisobfaktura_core.py"
    exec(compile(source, "hisobfaktura_core.py", "exec"), module.__dict__)
    return module


def load_module():
    """Ishga tushadigan birinchi nusxani topadi: internet, kesh, zaxira.

    Kesh faqat yangi kod xatosiz yuklangandan keyin yangilanadi. Aks holda
    buzuq versiya oxirgi ishlagan nusxani o'chirib yuborardi.
    (modul, holat_xabari) qaytaradi."""
    cache_path = os.path.join(_cache_dir(), "hisobfaktura_core.py")

    try:
        source = _load_from_url()
    except Exception:  # noqa: BLE001
        reason = "Internetga ulanib bo'lmadi"
    else:
        try:
            module = _exec_module(source)
        except Exception as exc:  # noqa: BLE001
            reason = f"Yangi versiyada xatolik topildi ({exc})"
        else:
            _save_cache(cache_path, source)
            return module, "✓ Internetdan eng so'nggi versiya yuklab olindi."

    source = _read_text(cache_path)
    if source:
        try:
            return (
                _exec_module(source),
                f"⚠ {reason} — avval yuklab olingan versiya ishlatildi.",
            )
        except Exception:  # noqa: BLE001
            pass

    with open(_bundled_fallback_path(), encoding="utf-8") as f:
        source = f.read()
    return (
        _exec_module(source),
        f"⚠ {reason} — dastur ichidagi zaxira versiya ishlatildi.",
    )


def main():
    try:
        module, status = load_module()
    except Exception as exc:  # noqa: BLE001
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Xatolik", f"Dasturni ishga tushirib bo'lmadi:\n{exc}")
        return

    os.environ["HF2PL_UPDATE_STATUS"] = status
    module.main()


if __name__ == "__main__":
    main()
