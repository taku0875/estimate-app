"""標準見積書(Excel)から backend/catalog.json を作り直す。

使い方:  python tools/import_standards.py <標準見積書を置いたフォルダ>
  フォルダには次の5ファイルが必要(ファイル名の「(4)」などの番号は問わない):
    リノベーション工事_標準見積書*.xlsx / 水回り工事_標準見積書*.xlsx / 外装工事_標準見積書*.xlsx
    内装工事_標準見積書*.xlsx / 外構工事_標準見積書*.xlsx

作るもの
  大項目 1〜23  : リノベーション標準の全項目(順番どおり)。水回り標準に入る行には sets=["mizumawari"]
  大項目 31〜34 : 外装標準(A 屋根 / B 外壁 / C その他 / D 諸経費)
  大項目 35〜37 : 内装標準 / 外構標準 / 諸経費(内装・外構で共通)
設備(fixtures)の印は、いまの catalog.json から項目名で引き継ぐ。
"""
import difflib
import glob
import json
import os
import sys

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CATALOG = os.path.join(ROOT, "backend", "catalog.json")
HEADER_TEXT = "（内\u3000訳\u3000明\u3000細）"


def parse(path):
    """標準見積書の「見積書」シートを読み、詳細の大項目ごとに行を返す。
    [{no, name, header, rows:[{group,name} | {name,spec,qty,unit,note}]}]"""
    ws = openpyxl.load_workbook(path)["見積書"]
    blocks, cur, seen_header = [], None, False
    for r in ws.iter_rows():
        v = [c.value for c in r]
        a, b, g = v[0], v[1], v[6]
        if a == HEADER_TEXT:
            seen_header = True
            continue
        if a is not None and b and v[3] is None and g is None:  # 詳細の大項目行(概要の行は数量・金額の式があるので入らない)
            cur = {"no": a, "name": b, "header": seen_header, "rows": []}
            blocks.append(cur)
            seen_header = False
            continue
        if cur is None or b is None or a is not None:
            continue
        if b == "小\u3000計":
            cur = None
            continue
        if g is None and str(b).startswith("【"):
            cur["rows"].append({"group": True, "name": b})
        elif isinstance(g, str) and g.startswith("=IF("):
            cur["rows"].append({"name": b, "spec": v[2] or "", "qty": v[3], "unit": v[4], "note": v[7] or ""})
    return blocks


def find(folder, key):
    hits = [p for p in glob.glob(os.path.join(folder, f"{key}_標準見積書*.xlsx")) if not os.path.basename(p).startswith("~")]
    if not hits:
        sys.exit(f"{key}_標準見積書*.xlsx が見つかりません")
    return max(hits, key=os.path.getmtime)


def item_dict(row, extra=None):
    if row.get("group"):
        d = {"name": row["name"], "group": True}
    else:
        d = {"name": row["name"], "spec": row["spec"], "qty": row["qty"], "unit": row["unit"]}
        if row["note"]:
            d["note"] = row["note"]
    d.update(extra or {})
    return d


def same_row(a, b):
    return all(a.get(k) == b.get(k) for k in ("group", "name", "qty", "unit", "note"))


def main(folder):
    reno, mizu = parse(find(folder, "リノベーション工事")), parse(find(folder, "水回り工事"))
    ext, inte, land = parse(find(folder, "外装工事")), parse(find(folder, "内装工事")), parse(find(folder, "外構工事"))
    old = json.load(open(CATALOG, encoding="utf8"))
    old_cats = {c["id"]: c for c in old["categories"]}
    cats, notes = [], []

    # ---- 1〜23: リノベーション標準 + 水回りの印
    mizu_by_name = {b["name"]: b for b in mizu}
    solo_ids = []
    for n, blk in enumerate(reno, 1):
        oc = old_cats[n]
        if oc["name"] != blk["name"]:
            sys.exit(f"大項目{n}の名前が違います: {oc['name']} / {blk['name']}")
        # 設備(fixtures)などの印を、名前で引き継ぐ(同名は順に)
        carry = {}
        for it in oc["items"]:
            keep = {k: it[k] for k in ("fixtures", "basis", "factor", "minFloors", "structures") if k in it}
            if keep:
                carry.setdefault(it["name"], []).append(keep)
        rows = [dict(r) for r in blk["rows"]]
        for r in rows:
            if carry.get(r["name"]):
                r["_extra"] = carry[r["name"]].pop(0)
        # 諸経費は、リノベ標準と他の標準で摘要が違う。水回りのみのときは、他の標準と同じ大項目37を使う
        mb = None if blk["name"].startswith("諸経費") else mizu_by_name.get(blk["name"])
        if mb:
            solo_ids.append(n)
            A, B = [(r.get("group", False), r["name"]) for r in rows], [(r.get("group", False), r["name"]) for r in mb["rows"]]
            sm = difflib.SequenceMatcher(None, A, B, autojunk=False)
            out = []
            for op, i1, i2, j1, j2 in sm.get_opcodes():
                if op == "equal":
                    for i, j in zip(range(i1, i2), range(j1, j2)):
                        if not same_row(rows[i], mb["rows"][j]):
                            notes.append(f"  水回りと内容が違う: {blk['name']} / {rows[i]['name']}  {rows[i].get('note')!r} ≠ {mb['rows'][j].get('note')!r}")
                        rows[i]["_sets"] = True
                        out.append(rows[i])
                else:
                    out.extend(rows[i1:i2])
                    for j in range(j1, j2):
                        r = dict(mb["rows"][j])
                        r["_sets"], r["_only"] = True, True
                        notes.append(f"  水回り専用: {blk['name']} / {r['name']}")
                        out.append(r)
            rows = out
        items = []
        for r in rows:
            extra = dict(r.get("_extra", {}))
            if r.get("_sets"):
                extra["sets"] = ["mizumawari"]
            if r.get("_only"):
                extra["only"] = "mizumawari"
            items.append(item_dict(r, extra))
        cat = {"id": n, "name": blk["name"], "items": items}
        if not blk["header"] and n > 1:
            cat["header"] = False
        cats.append(cat)
    missing = [b["name"] for b in mizu if b["name"] not in {r["name"] for r in reno}]
    if missing:
        sys.exit(f"水回り標準にだけある大項目: {missing}")

    # ---- 外装 31〜34 / 内装 35 / 外構 36 / 諸経費 37
    def std_cat(cid, blk, **kw):
        c = {"id": cid, "name": blk["name"]}
        if isinstance(blk["no"], str):
            c["no"] = blk["no"]
        if not blk["header"] and cid not in (31, 35, 36):
            c["header"] = False
        c["items"] = [item_dict(r, kw.get("tag", {}).get(i)) for i, r in enumerate(blk["rows"])]
        return c

    for cid, blk in zip((31, 32, 33, 34), ext):
        cats.append(std_cat(cid, blk))

    # 内装: 張り替え/塗り替え/上張りの見出しと、その下の項目に scopes を付ける(その他の見出し以降は付けない)
    variant_of = {"【張り替え": "replace", "【塗り替え": "repaint", "【上張り": "overlay"}
    ib = inte[0]
    tag, cur = {}, None
    for i, r in enumerate(ib["rows"]):
        if r.get("group"):
            cur = next((v for k, v in variant_of.items() if r["name"].startswith(k)), None)
        if cur:
            keys = [cur]
            if not r.get("group") and cur == "replace" and ("上張りにも使用" in r["note"] or "張り替え・上張りの両方" in r["note"]):
                keys.append("overlay")
            tag[i] = {"scopes": [f"interior:{k}" for k in keys]}
    cats.append(std_cat(35, ib, tag=tag))
    cats.append(std_cat(36, land[0]))
    if [r["name"] for r in inte[1]["rows"]] != [r["name"] for r in land[1]["rows"]] or inte[1]["name"] != land[1]["name"]:
        sys.exit("内装と外構の諸経費が違います")
    cats.append(std_cat(37, inte[1], tag={i: {"sets": ["mizumawari"]} for i in range(len(inte[1]["rows"]))}))  # 水回りのみのときも、この諸経費を使う

    # ---- 種類(presets)
    presets = old["presets"]
    for p in presets:
        f = p["format"]
        if f == "mizumawari":
            p["solo_ids"] = solo_ids + [37]
        elif f == "exterior":
            p["solo_variants"] = [
                {"key": "roof", "name": "屋根", "ids": [31, 33, 34]},
                {"key": "wall", "name": "外壁", "ids": [32, 33, 34]},
            ]
        elif f == "interior":
            p["solo_variants"] = [{"key": k, "name": n, "ids": [35, 37]} for k, n in (("replace", "張り替え"), ("repaint", "塗り替え"), ("overlay", "上張り"))]
        elif f == "landscape":
            p["ids"] = [18, 22]   # 他の種類と組み合わせるとき: リノベーション標準の外構工事 + 諸経費
            p["solo_ids"] = [36, 37]

    old["categories"] = cats
    with open(CATALOG, "w", encoding="utf8", newline="\n") as f:
        json.dump(old, f, ensure_ascii=False, indent=1)
        f.write("\n")
    print("書き出し:", CATALOG)
    print("大項目:", len(cats), " 項目数:", sum(len([i for i in c["items"] if not i.get("group")]) for c in cats))
    print("\n".join(notes) or "  (水回り標準との食い違いなし)")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else os.path.expanduser("~/Downloads"))
