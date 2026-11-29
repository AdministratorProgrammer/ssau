#!/usr/bin/env python3
"""Add Zotero highlight annotations to the Liang et al. CCS 2024 PDF.

The highlights correspond to the text blocks actually used in the presentation.
Run with Zotero closed. A timestamped backup of zotero.sqlite is created first.
"""

import datetime
import html
import json
import os
import random
import re
import shutil
import sqlite3
import string
import subprocess

BASE = "/home/premility/Desktop/hub/ssau/research-fundamentals/lab-3"
PDF = os.path.join(
    BASE, "WebAppSec_Review/files/40/",
    "Liang et al. - 2024 - Internet's Invisible Enemy Detecting and "
    "Measuring Web Cache Poisoning in the Wild.pdf",
)
BBOX = "/tmp/liang_bbox.html"
DB = "/home/premility/Zotero/zotero.sqlite"
PARENT_ATTACHMENT = 40  # PDF attachment of article item 39
LIBRARY = 1

# Phrases that were really used on the slides + a short Russian comment.
SNIPPETS = [
    ("prior works on WCP vulnerability have been fragmented and conducted in a case-by-case form",
     "Слайд 3:research gap"),
    ("We propose HCache, a novel testing methodology to facilitates the widespread identification of WCP vulnerabilities",
     "Слайд 5: core idea / метод"),
    ("over 1,000 websites across 172 domains, representing 17% of the evaluated domains",
     "Слайд 9: масштаб проблемы"),
    ("Web Cache Poisoning (WCP) is to induce the application to store malicious content in the cache",
     "Слайд 3: что такое WCP"),
    ("The cache key serves as the unique identifier",
     "Слайд 4: cache key"),
    ("cache-key-aware approach",
     "Слайд 5: Q1 — генерация тестов"),
    ("We design a three-phase testing approach to detect WCP",
     "Слайд 7: Q2 — три запроса"),
    ("we employ cache buster variables in our request parameters to isolate web caches",
     "Слайд 7: Q3 — безопасность"),
    ("HCache comprises three core modules",
     "Слайд 6: архитектура HCache"),
    ("A total of 22,114 domains containing 51,596 different URL links were tested",
     "Слайд 8: выборка эксперимента"),
    ("In total, 14 types of attack techniques are discovered by HCache, 7 of which are newly discovered vectors",
     "Слайд 9: 14 типов атак"),
    ("About 90% of the websites share caches",
     "Слайд 10: HTTP/1.1 и HTTP/2"),
    ("Add additional headers as the cache key",
     "Слайд 11: защита"),
    ("WCP threat is a widespread security issue on the Internet, and discloses that WCP threat still exists in the new incoming protocols",
     "Слайд 12: выводы"),
]


def norm(word):
    return re.sub(r"^[^A-Za-z0-9]+|[^A-Za-z0-9]+$", "", word.lower())


def load_pages():
    if not os.path.exists(BBOX):
        subprocess.run(["pdftotext", "-bbox-layout", PDF, BBOX], check=True)
    raw = open(BBOX, encoding="utf-8").read()
    pages = []
    for width, height, body in re.findall(
        r'<page width="([\d.]+)" height="([\d.]+)">(.*?)</page>', raw, re.S
    ):
        words = []
        for match in re.finditer(
            r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" '
            r'yMax="([\d.]+)">(.*?)</word>', body, re.S
        ):
            x1, y1, x2, y2 = map(float, match.groups()[:4])
            token = html.unescape(re.sub("<[^>]+>", "", match.group(5)))
            words.append((token, x1, y1, x2, y2))
        pages.append((float(width), float(height), words))
    return pages


def find_phrase(pages, phrase):
    target = [norm(w) for w in phrase.split()]
    for page_index, (_, height, words) in enumerate(pages):
        seq = [norm(w[0]) for w in words]
        for start in range(len(seq) - len(target) + 1):
            if seq[start:start + len(target)] == target:
                hits = words[start:start + len(target)]
                lines = {}
                for _, x1, y1, x2, y2 in hits:
                    key = round(y1 / 3)
                    lines.setdefault(key, []).append((x1, y1, x2, y2))
                rects = []
                for group in lines.values():
                    rects.append([
                        round(min(w[0] for w in group), 3),
                        round(height - max(w[3] for w in group), 3),
                        round(max(w[2] for w in group), 3),
                        round(height - min(w[1] for w in group), 3),
                    ])
                rects.sort(key=lambda r: -r[1])
                return page_index, rects
    raise ValueError("Phrase not found: " + phrase)


def make_key(connection):
    alphabet = "23456789ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz"
    existing = {row[0] for row in connection.execute("select key from items")}
    while True:
        key = "".join(random.choice(alphabet) for _ in range(8))
        if key not in existing:
            existing.add(key)
            return key


def main():
    pages = load_pages()
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    backup = DB + ".before-zotero-annotations-" + stamp
    shutil.copy2(DB, backup)
    print("backup:", backup)

    con = sqlite3.connect(DB)
    cur = con.cursor()
    next_id = cur.execute("select max(itemID) from items").fetchone()[0] + 1
    client_version = cur.execute("select max(clientVersion) from items").fetchone()[0]
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    added = 0
    for phrase, comment in SNIPPETS:
        page, rects = find_phrase(pages, phrase)
        top = max(r[1] for r in rects)
        left = min(r[0] for r in rects)
        sort_index = "%05d|%05d|%05d" % (page, int(top), int(left))
        position = json.dumps({"pageIndex": page, "rects": rects},
                              ensure_ascii=False, separators=(",", ":"))
        item_id, key = next_id, make_key(con)
        client_version += 1
        cur.execute(
            "insert into items (itemID,itemTypeID,dateAdded,dateModified,"
            "clientDateModified,libraryID,key,version,clientVersion,synced) "
            "values (?,1,?,?,?,?,?,0,?,0)",
            (item_id, now, now, now, LIBRARY, key, client_version),
        )
        cur.execute(
            "insert into itemAnnotations (itemID,parentItemID,type,authorName,"
            "text,textNormalized,comment,commentNormalized,color,pageLabel,"
            "sortIndex,position,isExternal) values (?,?,1,NULL,?,?,?,?,?,?,?,?,0)",
            (item_id, PARENT_ATTACHMENT, phrase, norm(" ".join(phrase.split())),
             comment, comment.lower(), "#ffd400", str(page + 1),
             sort_index, position),
        )
        print("p%02d  %s  %s" % (page + 1, key, comment))
        next_id += 1
        added += 1

    con.commit()
    count = con.execute(
        "select count(*) from itemAnnotations where parentItemID=?",
        (PARENT_ATTACHMENT,),
    ).fetchone()[0]
    con.close()
    print("added:", added, "total annotations on PDF:", count)


if __name__ == "__main__":
    main()
