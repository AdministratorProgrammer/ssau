#!/usr/bin/env python3
"""Copy the 14 article highlights to every duplicate PDF attachment.

Run this ONLY when Zotero is fully closed (File -> Quit), because Zotero
keeps the library cached in memory and holds a lock on zotero.sqlite.
"""

import datetime as dt
import random
import shutil
import sqlite3
from pathlib import Path

DB = Path("/home/premility/Zotero/zotero.sqlite")
BACKUP = DB.with_name("zotero.sqlite.before-duplicate-fix-" + dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
ALPHABET = "abcdefghijkmnopqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"
NOW = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def unique_key(cur):
    while True:
        key = "".join(random.choice(ALPHABET) for _ in range(8))
        if not cur.execute("SELECT 1 FROM items WHERE key=?", (key,)).fetchone():
            return key


def attachments_for_title(cur, pattern):
    rows = cur.execute("""
        SELECT i.itemID, i.key, v.value AS title
        FROM items i
        JOIN itemData d ON d.itemID = i.itemID
          AND d.fieldID = (SELECT fieldID FROM fields WHERE fieldName='title')
        JOIN itemDataValues v ON v.valueID = d.valueID
        WHERE v.value LIKE ?
        ORDER BY i.itemID
    """, (pattern,)).fetchall()
    out = []
    for item_id, key, title in rows:
        for att in cur.execute("""
            SELECT itemID, path FROM itemAttachments WHERE parentItemID=?
        """, (item_id,)).fetchall():
            out.append((item_id, key, title, att[0], att[1]))
    return out


def main():
    if not DB.exists():
        raise SystemExit("Zotero database not found: %s" % DB)
    shutil.copy2(DB, BACKUP)
    print("backup:", BACKUP)

    con = sqlite3.connect(DB)
    con.execute("PRAGMA busy_timeout=5000")
    cur = con.cursor()
    cur.execute("BEGIN IMMEDIATE")

    atts = attachments_for_title(cur, "%Invisible Enemy%")
    print("attachments found:")
    for a in atts:
        print("  parent=%s key=%s attachment=%s path=%s" % (a[0], a[1], a[3], a[4]))

    source = None
    for a in atts:
        n = cur.execute(
            "SELECT count(*) FROM itemAnnotations WHERE parentItemID=? AND type=1",
            (a[3],)).fetchone()[0]
        print("  attachment %s has %d highlights" % (a[3], n))
        if n >= 14 and source is None:
            source = a[3]
    if source is None:
        raise SystemExit("No attachment with 14 highlights found; nothing to copy")

    cols = [r[1] for r in cur.execute("PRAGMA table_info(itemAnnotations)").fetchall()]
    col_sql = ",".join(cols)
    max_item = cur.execute("SELECT max(itemID) FROM items").fetchone()[0] or 0
    next_item = max_item + 1
    copied = 0

    for a in atts:
        target = a[3]
        if target == source:
            continue
        have = cur.execute(
            "SELECT count(*) FROM itemAnnotations WHERE parentItemID=? AND type=1",
            (target,)).fetchone()[0]
        if have >= 14:
            print("attachment %s already has %d highlights; skipped" % (target, have))
            continue
        rows = cur.execute(
            "SELECT %s FROM itemAnnotations WHERE parentItemID=? AND type=1 ORDER BY sortIndex" % col_sql,
            (source,)).fetchall()
        for row in rows:
            values = dict(zip(cols, row))
            new_id = next_item
            next_item += 1
            cur.execute("""
                INSERT INTO items
                (itemID,itemTypeID,dateAdded,dateModified,clientDateModified,
                 libraryID,key,version,clientVersion,synced)
                VALUES (?,1,?,?,?,1,?,0,1103,0)
            """, (new_id, NOW, NOW, NOW, unique_key(cur)))
            values["itemID"] = new_id
            values["parentItemID"] = target
            cur.execute(
                "INSERT INTO itemAnnotations (%s) VALUES (%s)" % (
                    col_sql, ",".join("?" for _ in cols)),
                [values[c] for c in cols])
            copied += 1
        print("copied %d highlights to attachment %s" % (len(rows), target))

    con.commit()
    print("total copied:", copied)
    print("integrity:", cur.execute("PRAGMA integrity_check").fetchone()[0])
    con.close()


if __name__ == "__main__":
    main()
