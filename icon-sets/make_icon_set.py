#!/usr/bin/env python3
"""Собирает zip-архив набора иконок для админ-панели (формат описан в README.md).

Использование:
    python3 make_icon_set.py <папка или zip с svg> "<Название набора>" <итоговый.zip>
"""
import json
import sys
import time
import uuid
import zipfile
from pathlib import Path

STATES = 3


def read_svgs(source: Path):
    """Возвращает [(имя_без_расширения, байты)] и словарь names.json, если он есть."""
    svgs, names = [], {}
    if source.is_dir():
        for p in sorted(source.rglob("*")):
            if p.suffix.lower() == ".svg":
                svgs.append((p.stem, p.read_bytes()))
            elif p.name == "names.json":
                names = json.loads(p.read_text(encoding="utf-8"))
    else:
        with zipfile.ZipFile(source) as z:
            for info in z.infolist():
                fname = info.filename.rsplit("/", 1)[-1]
                if fname.lower().endswith(".svg"):
                    svgs.append((fname[:-4], z.read(info)))
                elif fname == "names.json":
                    names = json.loads(z.read(info).decode("utf-8"))
    return svgs, names


def main():
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    source, set_name, out = Path(sys.argv[1]), sys.argv[2], Path(sys.argv[3])
    svgs, names = read_svgs(source)
    if not svgs:
        sys.exit(f"В {source} нет svg-файлов")

    icons, files = [], {}
    for stem, data in svgs:
        ids = [str(uuid.uuid4()) for _ in range(STATES)]
        for fid in ids:
            files[f"svg/{fid}.svg"] = data
        icons.append({
            "id": str(uuid.uuid4()),
            "name": names.get(stem, stem),
            "fileId": ids[0],
            "states": [{"id": n + 1, "fileId": fid} for n, fid in enumerate(ids)],
            "offset": [-24, -24],
        })

    set_json = {
        "id": str(uuid.uuid4()),
        "name": set_name,
        "hasClassCodes": False,
        "createdAt": str(int(time.time() * 1000)),
        "icons": icons,
    }

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for path, data in files.items():
            zo.writestr(path, data)
        zo.writestr("set.json", json.dumps(set_json, ensure_ascii=False, separators=(",", ":")))

    print(f"Готово: {out} — {len(icons)} иконок, {len(files)} svg-файлов")


if __name__ == "__main__":
    main()
