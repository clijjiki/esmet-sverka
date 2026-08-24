# -*- coding: utf-8 -*-
"""
Сборка сайта из одного шаблона.

  build/template.html  →  dist/sverka.html   тело для публикации (артефакт)
                       →  index.html         обычная страница (GitHub Pages, локально)

Шаблон — единственный источник правды; править надо только его.
"""
import io, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = os.path.join(ROOT, "build", "template.html")
LIB = os.path.join(ROOT, "vendor", "xlsx.full.min.js")
OUT_ARTIFACT = os.path.join(ROOT, "dist", "sverka.html")
OUT_PAGE = os.path.join(ROOT, "index.html")

B = chr(92)
html = io.open(TPL, encoding="utf-8").read()

# --- встраиваем SheetJS ---
lib = io.open(LIB, encoding="utf-8").read()

# В таблицах кодировок SheetJS есть литеральные U+FFFD (незанятые позиции).
# Внутри строковых литералов JS они равнозначны escape-последовательности,
# а публикация артефакта литеральный U+FFFD не принимает.
n_fffd = lib.count(u"�")
lib = lib.replace(u"�", B + "ufffd")

assert "/*__SHEETJS__*/" in html, "нет плейсхолдера SheetJS"
html = html.replace("/*__SHEETJS__*/", lib)

# --- две сборки ---
for path, prefix in ((OUT_ARTIFACT, ""), (OUT_PAGE, "<!doctype html>\n<html lang=\"ru\">\n")):
    body = prefix + html + ("\n</html>\n" if prefix else "")
    folder = os.path.dirname(path)
    if folder:
        try:
            os.makedirs(folder)
        except OSError:
            pass
    io.open(path, "w", encoding="utf-8", newline="\n").write(body)

size = round(len(html.encode("utf-8")) / 1024)
print("U+FFFD escaped:", n_fffd)
print("built:", OUT_ARTIFACT)
print("built:", OUT_PAGE)
print("size:", size, "KB")
