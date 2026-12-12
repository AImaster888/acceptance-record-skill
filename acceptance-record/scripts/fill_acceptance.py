# -*- coding: utf-8 -*-
"""驗收紀錄／初驗紀錄套版（工程會格式 em27／em26）

用法：python fill_acceptance.py 輸入.json 輸出.docx [--overwrite]
版本：v0.5（2026-12-12）
"""
import copy
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = Path(__file__).resolve().parent.parent
TEMPLATES = {"驗收": HERE / "templates" / "em27.docx", "初驗": HERE / "templates" / "em26.docx"}

KEYS = {
    "表別", "機關", "全部或部分", "日期", "時間", "地點",
    "案號及契約號", "廠商名稱", "標的名稱及數量摘要", "驗收批次", "採購金額級距",
    "履約期限", "完成履約日期", "履約有無逾期", "契約金額", "契約變更或加減價次數",
    "經過", "結果", "不符情形", "改善期限", "備註",
}
LEVELS = ["未達公告金額", "公告金額以上未達查核金額", "查核金額以上未達巨額", "巨額"]


def die(msg):
    sys.exit(f"錯誤：{msg}")


def new_run(text, sz=28, bold=False, underline=False):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    f = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:eastAsia", "w:hAnsi"):
        f.set(qn(a), "標楷體")
    rpr.append(f)
    if bold:
        rpr.append(OxmlElement("w:b"))
    s = OxmlElement("w:sz")
    s.set(qn("w:val"), str(sz))
    rpr.append(s)
    if underline:
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def box_run(checked, sz=28):
    """Wingdings 方框：□＝F0A8、☑＝F0FE（跟採購金額欄的打勾樣式一致）。"""
    r = new_run("", sz=sz)
    r.remove(r.find(qn("w:t")))
    sym = OxmlElement("w:sym")
    sym.set(qn("w:font"), "Wingdings")
    sym.set(qn("w:char"), "F0FE" if checked else "F0A8")
    r.append(sym)
    return r


def clear_runs(p):
    for r in list(p._p):
        if r.tag != qn("w:pPr"):
            p._p.remove(r)


def set_cell(cell, text):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    clear_runs(p)
    p._p.append(new_run(text))


def tick_syms(cell, chosen_index):
    """把儲存格內第 chosen_index 個 □（Monotype Sorts 符號）換成打勾方框（Wingdings ☑），其餘不動。
    用符號字型替換、不改成全形文字，寬度跟原本一樣，才不會擠到換行。"""
    # 範本原本用 Monotype Sorts，很多電腦沒裝這個字型、方框會整個消失，所以全部換成 Wingdings
    syms = cell._tc.findall(".//" + qn("w:sym"))
    for i, s in enumerate(syms):
        s.set(qn("w:font"), "Wingdings")
        s.set(qn("w:char"), "F0FE" if i == chosen_index else "F0A8")
    return len(syms)


def fill_section(cell, heading_idx, next_heading_idx, lines):
    """把 lines 填進標題段落後面的空白段落；不夠就在最後一個空白段落後插入。"""
    paras = cell.paragraphs
    blanks = paras[heading_idx + 1:next_heading_idx]
    last = paras[heading_idx]._p
    for i, text in enumerate(lines):
        if i < len(blanks):
            p = blanks[i]._p
        else:
            p = copy.deepcopy(blanks[0]._p if blanks else last)
            for r in list(p):
                if r.tag != qn("w:pPr"):
                    p.remove(r)
            last.addnext(p)
        p.append(new_run(text, sz=BODY_SZ))
        last = p
    # 填完後只留一行空白，其餘多出的空白行刪掉，版面不會太空
    for b in blanks:
        if b.text.strip() and b not in blanks[:len(lines)]:
            die(f"預留空白處有範本文字「{b.text.strip()}」，範本可能換版")
    for b in blanks[len(lines) + 1:]:
        b._p.getparent().remove(b._p)
    # 留下的那一行空白縮成 6 號字，只當段落間隔
    if len(blanks) > len(lines):
        gap = blanks[len(lines)]._p
        for sz in gap.findall(".//" + qn("w:sz")):
            sz.set(qn("w:val"), "12")


BODY_SZ = 24  # 大格內容用 12 號字（範本標題 14 號），內容多時才放得進一頁


def keep_signature_together(table):
    """簽名區（大格以下各列）不跨頁拆開：列不可分割、段落與下一段同頁。"""
    for row in table.rows[7:]:
        trpr = row._tr.get_or_add_trPr()
        if trpr.find(qn("w:cantSplit")) is None:
            trpr.append(OxmlElement("w:cantSplit"))
    # 直接走每列的每個 w:p（上下合併的儲存格，python-docx 的 row.cells 只給第一格）
    for row in table.rows[7:-1]:
        for p in row._tr.iter(qn("w:p")):
            ppr = p.get_or_add_pPr()
            if ppr.find(qn("w:keepNext")) is None:
                ppr.insert(0, OxmlElement("w:keepNext"))


LIST_KEYS = ("經過", "不符情形", "改善期限", "備註")
DATE_RULES = [
    ("日期", r"\d{2,3}年\d{1,2}月\d{1,2}日", "115年12月12日"),
    ("時間", r"\d{2,3}年\d{1,2}月\d{1,2}日(上午|下午|中午)?\d{1,2}時\d{1,2}分", "115年12月12日上午10時30分（整點寫 10時0分）"),
    ("完成履約日期", r"\d{2,3}年\d{1,2}月\d{1,2}日", "115年11月27日"),
]


def check_calendar(key, v):
    import datetime
    y, m, d = (int(x) for x in re.match(r"(\d+)年(\d+)月(\d+)日", v).groups())
    try:
        datetime.date(y + 1911, m, d)
    except ValueError:
        die(f"「{key}」不是真的日期：{v}")
    t = re.search(r"日(上午|下午|中午)?(\d+)時(\d+)分", v)
    if t:
        ampm, hh, mm = t.group(1), int(t.group(2)), int(t.group(3))
        if mm > 59 or hh > (12 if ampm else 23) or (ampm and hh == 0 and ampm != "上午"):
            die(f"「{key}」時間不合理：{v}")


def load_json(src):
    def no_dup(pairs):
        keys = [k for k, _ in pairs]
        dup = sorted({k for k in keys if keys.count(k) > 1})
        if dup:
            die(f"JSON 有重複的欄位 {dup}，前一筆會被蓋掉，請合併成一個")
        return dict(pairs)
    try:
        data = json.loads(Path(src).read_text(encoding="utf-8"), object_pairs_hook=no_dup)
    except json.JSONDecodeError as e:
        die(f"JSON 格式錯誤：第 {e.lineno} 行第 {e.colno} 欄，{e.msg}")
    if not isinstance(data, dict):
        die("JSON 最外層要是物件 { … }")
    return data


def numbered(items):
    if len(items) == 1:
        return [items[0]]
    return [f"{i}.{t}" for i, t in enumerate(items, 1)]


def main(src, dst, overwrite=False):
    data = load_json(src)
    bad = set(data) - KEYS
    if bad:
        die(f"不認得的欄位 {sorted(bad)}，可用欄位：{sorted(KEYS)}")
    for k in ("表別", "結果", "全部或部分", "採購金額級距", "履約有無逾期"):
        if data.get(k) == "":
            del data[k]  # 選項欄位空字串＝沒講，當作省略
    kind = data.get("表別", "驗收")
    if not isinstance(kind, str):
        die("表別要寫成字串「驗收」或「初驗」")
    if kind not in TEMPLATES:
        die("表別只能是「驗收」或「初驗」")
    if kind == "驗收" and "時間" in data:
        die("驗收紀錄用「日期」，「時間」是初驗紀錄的欄位")
    if kind == "初驗" and "日期" in data:
        die("初驗紀錄用「時間」（例：115年12月12日上午10時30分）")
    for k, v in data.items():
        if k in LIST_KEYS:
            if not isinstance(v, list):
                die(f"「{k}」要寫成陣列")
            for i, item in enumerate(v, 1):
                if not isinstance(item, str) or not item.strip():
                    die(f"「{k}」第 {i} 項要是有文字的字串，現在是 {item!r}")
        elif not isinstance(v, str):
            die(f"「{k}」要寫成字串（例：契約變更次數寫 \"0次\"），現在是 {v!r}")
    for k, pat, eg in DATE_RULES:
        v = data.get(k, "")
        if v and not re.fullmatch(pat, v):
            die(f"「{k}」格式不對：{v!r}，例：{eg}")
        if v:
            check_calendar(k, v)
    result = data.get("結果")
    if result not in (None, "相符", "不符"):
        die("結果只能是「相符」或「不符」")
    if result == "相符" and data.get("不符情形"):
        die("結果寫「相符」卻有不符情形，請確認")
    if result is None and data.get("不符情形"):
        result = "不符"

    doc = Document(TEMPLATES[kind])
    p0, p1 = doc.paragraphs[0], doc.paragraphs[1]

    # 表頭：機關全銜（沒給就空白）＋ 表名 ＋ 全部／部分
    whole = data.get("全部或部分")
    if whole not in (None, "全部", "部分"):
        die("全部或部分只能是「全部」或「部分」")
    agency = data.get("機關", "")
    clear_runs(p0)
    p0._p.append(new_run(agency or "　" * 8, sz=32, bold=True))
    p0._p.append(new_run(f"　　{kind}紀錄　　", sz=32, bold=True))
    p0._p.append(box_run(whole == "全部"))
    p0._p.append(new_run("全部/"))
    p0._p.append(box_run(whole == "部分"))
    p0._p.append(new_run("部分"))
    # 去掉表頭底線，避免空白機關名留一條線
    for u in p0._p.findall(".//" + qn("w:u")):
        u.getparent().remove(u)

    # 日期（時間）與地點
    when_key = "時間" if kind == "初驗" else "日期"
    when = data.get(when_key, "")
    blank_when = "   年   月   日   午   時   分" if kind == "初驗" else "   年   月   日"
    clear_runs(p1)
    p1._p.append(new_run(f"{when_key}：{when or blank_when}"))
    p1._p.append(new_run("　　　　地點：" + data.get("地點", "")))

    t = doc.tables[0]
    rows = t.rows

    def cell_after(row, label):
        seen = False
        prev = None
        for c in row.cells:
            if c._tc is prev:
                continue
            prev = c._tc
            if seen:
                return c
            if c.text.strip() == label:
                seen = True
        die(f"範本找不到「{label}」，範本可能換版")

    for label in ("案號及契約號", "廠商名稱"):
        if data.get(label):
            set_cell(cell_after(rows[0], label), data[label])
    for label in ("標的名稱及數量摘要", "驗收批次"):
        if data.get(label):
            set_cell(cell_after(rows[1], label), data[label])
    lvl = data.get("採購金額級距")
    if lvl is not None and lvl not in LEVELS:
        die(f"採購金額級距只能是 {LEVELS}")
    n = tick_syms(cell_after(rows[2], "採購金額"), LEVELS.index(lvl) if lvl else -1)
    if n != 4:
        die(f"採購金額應有 4 個勾選框，範本只有 {n} 個")
    if data.get("履約期限"):
        set_cell(cell_after(rows[3], "履約期限"), data["履約期限"])
    if data.get("完成履約日期"):
        set_cell(cell_after(rows[4], "完成履約日期"), data["完成履約日期"])
    late = data.get("履約有無逾期")
    if late not in (None, "逾期", "未逾期"):
        die("履約有無逾期只能是「逾期」或「未逾期」")
    n = tick_syms(cell_after(rows[4], "履約有無逾期"), {"逾期": 0, "未逾期": 1}.get(late, -1))
    if n != 2:
        die(f"履約有無逾期應有 2 個勾選框，範本只有 {n} 個")
    if data.get("契約金額"):
        set_cell(cell_after(rows[5], "契約金額"), data["契約金額"])
    if data.get("契約變更或加減價次數"):
        set_cell(cell_after(rows[5], "契約變更或加減價次數"), data["契約變更或加減價次數"])

    # 大格：經過／結果／期限／備註
    big = rows[6].cells[0]
    heads = [i for i, p in enumerate(big.paragraphs) if p.text.startswith("[")]
    want = [f"[{kind}經過]", f"[{kind}結果]", "[改善、拆除、重作、退貨、換貨之期限]", "[備註]"]
    got = [big.paragraphs[i].text.split("：")[0].strip() for i in heads]
    if got != want:
        die(f"大格標題與範本預期不符：{got}，範本可能換版")
    paras = big.paragraphs
    # 相符／不符：拿掉 □ 項目符號，改成文字勾選框
    opts = [p.text for p in paras[heads[1] + 1:heads[1] + 3]]
    if not (opts[0].startswith("與契約、圖說、貨樣規定相符") and opts[1].startswith("與契約、圖說、貨樣規定不符")):
        die(f"範本的相符／不符兩行文字不對：{opts}，範本可能換版")
    for p in paras[heads[1] + 1:heads[1] + 3]:
        ppr = p._p.pPr
        num = ppr.find(qn("w:numPr")) if ppr is not None else None
        if num is None:
            die("範本的相符／不符兩行不是項目符號，範本可能換版")
        ppr.remove(num)
        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            ind.set(qn("w:hanging"), "0")
            ind.set(qn("w:left"), "204")
        is_match = p.text.startswith("與契約、圖說、貨樣規定相符")
        checked = (result == "相符" and is_match) or (result == "不符" and not is_match)
        first = [c for c in p._p if c.tag == qn("w:r")][0]
        first.addprevious(box_run(checked))
        first.addprevious(new_run(" "))

    sections = [
        (heads[0], heads[1], numbered(data.get("經過", []))),
        (heads[1] + 2, heads[2], numbered(data.get("不符情形", []))),
        (heads[2], heads[3], numbered(data.get("改善期限", []))),
        (heads[3], len(paras), numbered(data.get("備註", []))),
    ]
    # 從後往前填，插入段落不影響前面的索引
    for h, nxt, lines in reversed(sections):
        if lines:
            fill_section(big, h, nxt, lines)
        else:
            # 沒填的段落只留 2 行空白給人手寫，其餘刪掉，內容多時才放得進一頁
            blanks = big.paragraphs[h + 1:nxt]
            if any(b.text.strip() for b in blanks):
                die("預留空白處有範本文字，範本可能換版")
            for b in blanks[2:]:
                b._p.getparent().remove(b._p)

    keep_signature_together(t)
    if Path(dst).exists() and not overwrite:
        die(f"{dst} 已存在。先把舊檔改名備份，或確認要覆蓋再加 --overwrite")
    Path(dst).parent.mkdir(parents=True, exist_ok=True)
    doc.save(dst)
    print(f"已輸出：{dst}")


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if a != "--overwrite"]
    if len(args) != 2:
        sys.exit("用法：python fill_acceptance.py 輸入.json 輸出.docx [--overwrite]")
    main(args[0], args[1], overwrite="--overwrite" in sys.argv)
