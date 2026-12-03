#!/usr/bin/env python3
"""Скачивает свежие файлы studentam_ГГГГ-ММ-ДД.xlsx из публичной папки
Яндекс Диска и собирает docs/schedule.json для одной группы.

Проверка на локальном файле:
    python fetch_schedule.py --local studentam_2026-12-03.xlsx
"""
import argparse
import io
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone

import openpyxl
import requests

# ---- настройки -----------------------------------------------------------
PUBLIC_KEY = os.environ.get("YADISK_PUBLIC_KEY", "https://disk.yandex.ru/d/g3_4Rr1v5k-WDQ")
GROUP = os.environ.get("GROUP", "БУХ-25-9")
OUT = os.environ.get("OUT", "docs/schedule.json")
TZ = timezone(timedelta(hours=7))  # Кемерово
FILE_RE = re.compile(r"^studentam[_ -]*(\d{4}-\d{2}-\d{2}).*\.xlsx$", re.I)
GROUP_RE = re.compile(r"^\d?[А-ЯЁ]+(?:\s?[А-ЯЁ]+)*-\d{2}-\d+$")
BLOCK_COLS = (2, 8, 14, 20)  # B, H, N, T: начало каждого блока группы

LATIN_TO_CYR = str.maketrans("ABCEHKMOPTXY", "АВСЕНКМОРТХУ")


def norm(text):
    return re.sub(r"\s+", "", str(text)).upper().translate(LATIN_TO_CYR)


def merged_end(ws, row, col):
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.max_col
    return col


def clean(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def is_header_row(ws, row):
    if ws.cell(row, 1).value is not None:
        return False
    return any(
        ws.cell(row, c).value and GROUP_RE.match(norm(ws.cell(row, c).value))
        for c in BLOCK_COLS
    )


def parse_workbook(source, fallback_date=None, group=GROUP):
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    target = norm(group)

    title = clean(ws["A1"].value)
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", title)
    date = f"{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else fallback_date

    header = None
    for r in range(1, ws.max_row + 1):
        for c in BLOCK_COLS:
            v = ws.cell(r, c).value
            # допускаем хвост в ячейке, например «1ИСИП-25-9 (заочное)»
            if v and norm(v).startswith(target) and ws.cell(r, 1).value is None:
                header = (r, c)
    if header is None:
        # подсказка для лога: похожие названия, которые есть в файле
        core = target.lstrip("0123456789")
        seen = sorted({clean(ws.cell(r, c).value) for r in range(1, ws.max_row + 1)
                       for c in BLOCK_COLS
                       if ws.cell(r, c).value and core in norm(ws.cell(r, c).value)})
        print(f"  группа {group} не найдена; похожие заголовки: {seen}")
        return date, ws.title, None  # группы в этот день нет в файле

    r0, base = header
    lessons = []
    r = r0 + 1
    while r <= ws.max_row and not is_header_row(ws, r):
        a = ws.cell(r, 1).value
        if a is not None and str(a).strip().isdigit():
            pair = int(str(a).strip())
            disc = lambda col: clean(ws.cell(r, col).value)
            teach = lambda col: clean(ws.cell(r + 1, col).value)
            end = merged_end(ws, r, base)
            whole = end >= base + 3 or (
                not disc(base + 1) and not disc(base + 2) and not disc(base + 3)
                and disc(base + 4)
            )
            if whole:
                if disc(base):
                    lessons.append(dict(pair=pair, subject=disc(base), room=disc(base + 4),
                                        teacher=teach(base), subgroup=0))
            else:
                for dc, ac, sub in ((base, base + 1, 1), (base + 2, base + 3, 2)):
                    if disc(dc):
                        lessons.append(dict(pair=pair, subject=disc(dc), room=disc(ac),
                                            teacher=teach(dc), subgroup=sub))
        r += 1
    return date, ws.title, lessons


def list_remote():
    resp = requests.get(
        "https://cloud-api.yandex.net/v1/disk/public/resources",
        # сортировка от новых к старым: иначе при >200 файлов свежие не попадут в список
        params={"public_key": PUBLIC_KEY, "limit": 200, "sort": "-name"},
        timeout=30,
    )
    resp.raise_for_status()
    items = resp.json().get("_embedded", {}).get("items", [])
    found = {}
    for it in items:
        m = FILE_RE.match(it.get("name", ""))
        if m and it.get("file"):
            found[m.group(1)] = it["file"]
    names = [it.get("name", "") for it in items]
    print(f"на диске получено элементов: {len(items)}; подходящих файлов: {len(found)}")
    print("первые имена в списке:", names[:5])
    print("самые новые даты:", sorted(found)[-3:])
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--local", nargs="*", help="разобрать локальные xlsx вместо скачивания")
    args = ap.parse_args()

    today = datetime.now(TZ).date()
    days = {}

    if args.local:
        sources = [(p, open(p, "rb")) for p in args.local]
    else:
        remote = list_remote()
        keep = sorted(d for d in remote if d >= (today - timedelta(days=1)).isoformat())
        sources = []
        for d in keep:
            data = requests.get(remote[d], timeout=60)
            data.raise_for_status()
            sources.append((d, io.BytesIO(data.content)))

    for name, fh in sources:
        fallback = None
        m = re.search(r"(\d{4}-\d{2}-\d{2})", str(name))
        if m:
            fallback = m.group(1)
        try:
            date, weekday, lessons = parse_workbook(fh, fallback)
        except Exception as e:  # один битый файл не должен ронять всё
            print(f"пропускаю {name}: {e}", file=sys.stderr)
            continue
        if date is None:
            continue
        print(f"  {date}: группа {'найдена' if lessons is not None else 'НЕ найдена'}, пар: {len(lessons or [])}")
        days[date] = {"weekday": weekday, "lessons": lessons if lessons is not None else [],
                      "group_found": lessons is not None}

    result = {
        "group": GROUP,
        "updated": datetime.now(TZ).isoformat(timespec="minutes"),
        "days": dict(sorted(days.items())),
    }
    # если расписание не изменилось, оставляем прежнюю метку времени,
    # чтобы бот не делал лишних коммитов
    try:
        with open(OUT, encoding="utf-8") as f:
            old = json.load(f)
        if old.get("days") == result["days"] and old.get("group") == GROUP:
            result["updated"] = old.get("updated", result["updated"])
    except (OSError, ValueError):
        pass
    os.makedirs(os.path.dirname(OUT) or ".", exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    print(f"готово: {len(days)} дн. -> {OUT}")


if __name__ == "__main__":
    main()
