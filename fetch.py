"""住む県で、受ける医療は何倍違うか
厚生労働省 NDBオープンデータ（最新回）の
  医科診療行為（算定回数）・処方薬（数量） の『都道府県別』『性・年齢別』の表と、
総務省 住民基本台帳の都道府県別・男女別・年齢階級別人口 を組み合わせ、
年齢・男女の構成を補正した標準化比（間接法、全国＝100）を項目ごとに計算する。
ファイルの見分けはリンク文字ではなく中身（見出しに47都道府県が並ぶか、年齢階級が並ぶか）で行う。
"""
import io
import re
import unicodedata
from collections import defaultdict

from lib import oc

TOP = "https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177182.html"
JUKI = "https://www.soumu.go.jp/main_sosiki/jichi_gyousei/daityo/jinkou_jinkoudoutai-setaisuu.html"
PREFSET = set(oc.PREF)
MIN_TOTAL = 20000      # 全国の件数がこれ未満の項目は除く
MIN_EXP = 100          # 期待件数がこれ未満の県はその項目の計算から外す
MIN_PREFS = 44         # 計算に使える県がこれ未満の項目は除く
AGE_CAP = 85           # 年齢階級は 85歳以上 にまとめる（NDB と住基で区切りが違っても合うように）

CHUMOKU = [            # 「注目」タブ：身近で、地域差がよく話題になる項目（名前に含まれる言葉）
    ("白内障の手術", r"水晶体再建術"), ("胃カメラ", r"EF[-－‐]?胃・十二指腸|胃・十二指腸ファイバースコピー"),
    ("大腸カメラ", r"EF[-－‐]?大腸|大腸ファイバースコピー"), ("ＭＲＩ", r"MRI撮影|ＭＲＩ撮影"), ("ＣＴ", r"CT撮影|ＣＴ撮影"),
    ("骨密度", r"骨塩定量"), ("腰・背骨の手術", r"脊椎固定術|椎弓切除|椎弓形成|椎間板摘出"),
    ("ひざ・股関節の人工関節", r"人工関節置換術"), ("扁桃腺の手術", r"口蓋扁桃手術"), ("帝王切開", r"帝王切開"),
    ("盲腸の手術", r"虫垂切除"), ("心臓カテーテル治療", r"経皮的冠動脈"), ("胆のうの手術", r"胆嚢摘出"),
    ("前立腺の検査", r"PSA|ＰＳＡ"), ("リハビリ", r"運動器リハビリテーション料|脳血管疾患等リハビリテーション料"),
    ("精神科の治療", r"通院・在宅精神療法|通院精神療法"), ("在宅でのみとり", r"看取り加算|在宅ターミナルケア"),
    ("睡眠薬・抗不安薬", r"催眠鎮静剤|抗不安剤"), ("抗生物質", r"抗生物質|合成抗菌剤"), ("湿布・痛み止め", r"鎮痛.*消炎|消炎.*鎮痛"),
    ("ビタミン剤", r"ビタミン"), ("漢方薬", r"漢方製剤"),
]


def nk(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s if s is not None else "")))


def age_lb(s):
    """'0~4歳' '5歳~9歳' '85歳以上' '100歳以上' → 下限の年齢。年齢でなければ None。"""
    t = nk(s)
    m = re.fullmatch(r"(\d+)歳?[~〜\-－](\d+)歳", t)
    if m:   # 5歳刻みだけを使う（「15~64歳」のような合計の列は二重計上になるので除く）
        return int(m.group(1)) if int(m.group(2)) - int(m.group(1)) == 4 else None
    m = re.fullmatch(r"(\d+)歳以上", t)
    return int(m.group(1)) if m else None


def sex_of(s):
    t = nk(s)
    if t in ("男", "男性", "男計"):
        return "M"
    if t in ("女", "女性", "女計"):
        return "F"
    return None


def latest_page():
    html = oc.decode(oc.get(TOP))
    best = None
    for u, text, before in oc.anchors(TOP, r"0000177221", html):
        m = re.search(r"第(\d+)回", text)
        if m and (best is None or int(m.group(1)) > best[0]):
            best = (int(m.group(1)), u)
    oc.check(best, "NDBオープンデータの各回へのリンクが見つかりません")
    return best


def data_files(page):
    """ページ内の xlsx / zip。『公費レセプトを含まない』版は除き（含む版と中身が重なるため）、使う表だけを返す。"""
    html = oc.decode(oc.get(page))
    out = []
    for u, text, before in oc.anchors(page, r"\.(xlsx|zip)$", html):
        ctx = nk(before[-40:] + text)
        if "含まない" in ctx:
            continue
        out.append((u, nk(before[-120:] + " " + text)))
    oc.check(len(out) >= 5, "NDBのデータファイルのリンクが少なすぎます(%d)" % len(out))
    return out


WANT_NAME = re.compile(r"(都道府県別|性年齢別|性・年齢別)")
SKIP_NAME = re.compile(r"(二次医療圏|診療月|クロス|患者数|歯科|特定健診|質問票|特定保険医療材料|調剤行為|傷病)")


def want(label):
    return bool(WANT_NAME.search(label)) and not SKIP_NAME.search(label)


def section_of(label):
    if "処方薬" in label or "薬効" in label:
        return "drug"
    if "医科" in label or "算定回数" in label:
        return "ika"
    return None


def iter_tables(u, label):
    """(ファイル名, bytes) を返す。zip は中のxlsxを展開。"""
    b = oc.get(u, timeout=600, cache="ndb/" + u.rsplit("/", 1)[-1])
    if u.endswith(".zip"):
        for name, data in oc.unzip(b).items():
            n = nk(name)
            if n.lower().endswith((".xlsx", ".xls")) and want(n):
                yield n, data
    else:
        if want(label):
            yield label, b


def read_sheet(rows):
    """1シートを読み、('pref'|'age', {code: (name, category, {key: value})}) を返す。表でなければ None。"""
    hdr_i = kind = None
    for i, r in enumerate(rows[:40]):
        vals = [nk(c) for c in r]
        if sum(1 for v in vals if v in PREFSET) >= 45:
            hdr_i, kind = i, "pref"
            break
        if sum(1 for v in vals if age_lb(v) is not None) >= 12:
            hdr_i, kind = i, "age"
            break
    if hdr_i is None:
        return None
    width = max(len(r) for r in rows[:hdr_i + 1])
    # 見出しは複数行のことがあるので、上の行も合わせた列ごとの見出し文字列を作る（結合セルは右へ埋める）
    lines = []
    for k in range(max(0, hdr_i - 3), hdr_i + 1):
        line, last = [], ""
        for j in range(width):
            v = nk(rows[k][j]) if j < len(rows[k]) else ""
            last = v or (last if k < hdr_i else "")
            line.append(last if k < hdr_i else v)
        lines.append(line)
    head = ["|".join(x for x in col if x) for col in zip(*lines)]
    cur = rows[hdr_i]
    if kind == "pref":
        keys = {j: nk(cur[j]) for j in range(len(cur)) if nk(cur[j]) in PREFSET}
    else:
        keys = {}
        for j in range(len(cur)):
            lb = age_lb(cur[j])
            if lb is None:
                continue
            sx = None
            for line in lines[:-1]:
                sx = sex_of(line[j]) or sx
            if sx is None:
                return None          # 男女の区別が読めない表は使わない
            keys[j] = (sx, min(lb, AGE_CAP))
    first = min(keys)
    i_code = i_name = i_cat = None
    for j in range(first):
        h = head[j]
        if "コード" in h and ("診療行為" in h or "医薬品" in h) and "分類" not in h:
            i_code = j
        elif ("診療行為" in h or "医薬品名" in h) and "コード" not in h and "分類" not in h:
            i_name = j
        elif ("分類名" in h or "薬効分類名称" in h) and i_cat is None:
            i_cat = j
    if i_code is None or i_name is None:
        raise oc.DataError("コード・名前の列が見つかりません: %s" % head[:first])
    items = {}
    cat = ""
    for r in rows[hdr_i + 1:]:
        if i_cat is not None and i_cat < len(r) and nk(r[i_cat]):
            cat = nk(r[i_cat])
        code = nk(r[i_code]) if i_code < len(r) else ""
        code = re.sub(r"\.0$", "", code)
        if not re.fullmatch(r"[0-9A-Za-z]{6,12}", code):
            continue
        vals = defaultdict(float)
        for j, k in keys.items():
            v = oc.num(r[j]) if j < len(r) else None
            if v is not None:
                vals[k] += v
        name = nk(r[i_name])
        if code in items:
            for k, v in vals.items():
                items[code][2][k] += v
        else:
            items[code] = (name, cat, vals)
    return kind, items


def load_ndb(files):
    data = {"ika": {"pref": {}, "age": {}}, "drug": {"pref": {}, "age": {}}}
    import openpyxl
    n_files = 0
    for u, label in files:
        sec0 = section_of(label)
        for name, b in iter_tables(u, label):
            sec = section_of(name) or sec0
            if sec is None:
                continue
            try:
                wb = openpyxl.load_workbook(io.BytesIO(b), read_only=True, data_only=True)
            except Exception as e:  # noqa  旧形式の .xls など
                oc.log("skip", name, e)
                continue
            for ws in wb.worksheets:
                res = read_sheet(list(ws.iter_rows(values_only=True)))
                if not res:
                    continue
                kind, items = res
                tgt = data[sec][kind]
                for code, (nm, cat, vals) in items.items():
                    if code not in tgt:
                        tgt[code] = [nm, cat, defaultdict(float)]
                    for k, v in vals.items():
                        tgt[code][2][k] += v
                n_files += 1
                oc.log(sec, kind, name, ws.title, len(items))
    oc.check(n_files >= 4, "NDBの表を読めたのが少なすぎます(%d)" % n_files)
    for sec in data:
        oc.check(len(data[sec]["pref"]) > 100 and len(data[sec]["age"]) > 100,
                 "%s の都道府県別・性年齢別の項目が少なすぎます(%d, %d)" % (sec, len(data[sec]["pref"]), len(data[sec]["age"])))
    return data


def population():
    """住基の都道府県別・男女別・年齢階級別人口 → pop[県][(性, 年齢下限)]"""
    import openpyxl
    cands = oc.anchors(JUKI, r"\.xlsx?$")
    pick = [c for c in cands if "年齢" in c[1] and "都道府県" in c[1] and "総計" in c[1]] or \
           [c for c in cands if "年齢" in c[1] and "都道府県" in c[1] and "日本人" not in c[1] and "外国人" not in c[1]]
    oc.check(pick, "住民基本台帳の都道府県別・年齢階級別人口のExcelが見つかりません")
    for u, text, before in pick:
        wb = openpyxl.load_workbook(io.BytesIO(oc.get(u, timeout=300)), read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            hdr_i = next((i for i, r in enumerate(rows[:30]) if sum(1 for c in r if age_lb(c) is not None) >= 12), None)
            if hdr_i is None:
                continue
            ages = {j: min(age_lb(c), AGE_CAP) for j, c in enumerate(rows[hdr_i]) if age_lb(c) is not None}
            pop = defaultdict(lambda: defaultdict(float))
            pref = None
            for r in rows[hdr_i + 1:]:
                cells = [nk(c) for c in r]
                if any(("合計" in c or "全国" in c) for c in cells[:min(ages)]):
                    pref = None
                    continue
                p = next((c for c in cells[:min(ages)] if c in PREFSET), None)
                if p is None:
                    code = next((c for c in cells[:min(ages)] if re.fullmatch(r"\d{5,6}", c)), None)
                    if code and code[2:5] == "000" and 1 <= int(code[:2]) <= 47:
                        p = oc.pref_name(code)
                pref = p or pref
                sx = next((sex_of(c) for c in cells[:min(ages)] if sex_of(c)), None)
                if not pref or not sx:
                    continue
                for j, a in ages.items():
                    pop[pref][(sx, a)] += oc.num(r[j]) or 0
            if len(pop) == 47:
                tot = sum(sum(v.values()) for v in pop.values())
                oc.check(100e6 < tot < 140e6, "人口の合計が想定外です(%d)" % tot)
                m = re.search(r"令和(\d+)年", text)
                return pop, u, ("%d年1月1日" % (2018 + int(m.group(1)))) if m else ""
    raise oc.DataError("都道府県別・男女別・年齢階級別の人口表を読み取れません")


def scr(data_sec, pop):
    nat_pop = defaultdict(float)
    for p in pop.values():
        for k, v in p.items():
            nat_pop[k] += v
    out = []
    pref_tab, age_tab = data_sec["pref"], data_sec["age"]
    for code, (name, cat, pv) in pref_tab.items():
        if code not in age_tab:
            continue
        av = age_tab[code][2]
        tot_age = sum(av.values())
        tot_pref = sum(pv.values())
        if tot_pref < MIN_TOTAL or tot_age <= 0:
            continue
        bad = [k for k in av if k not in nat_pop]
        if bad:
            raise oc.DataError("NDBの年齢階級が人口表と合いません: %s" % bad[:5])
        rate = {k: v / nat_pop[k] for k, v in av.items() if nat_pop[k] > 0}
        exp = {p: sum(rate[k] * pop[p].get(k, 0) for k in rate) for p in oc.PREF}
        se = sum(exp.values())
        vals = {}
        for p in oc.PREF:
            o = pv.get(p)
            if o is None or o <= 0 or exp[p] * tot_pref / se < MIN_EXP:
                continue
            vals[p] = (o / tot_pref) / (exp[p] / se) * 100
        if len(vals) < MIN_PREFS:
            continue
        order = sorted(vals, key=vals.get)
        hi, lo = order[-1], order[0]
        top5 = sum(vals[p] for p in order[-5:]) / 5
        low5 = sum(vals[p] for p in order[:5]) / 5
        if low5 <= 0:
            continue
        out.append({"code": code, "name": name, "cat": cat, "total": tot_pref, "scr": vals,
                    "max_pref": hi, "max": vals[hi], "min_pref": lo, "min": vals[lo], "ratio": top5 / low5,
                    "top5": "、".join(order[-1:-6:-1]), "low5": "、".join(order[:5])})
    return out


ADMIN = re.compile(r"加算|入院料|基本料|管理料|体制|診療料|指導料|情報提供|処方箋料|処方料|調剤料|評価料|連携|初診|再診|外来診療|療養費|療養病棟|病棟|入院|医学管理|在宅時|施設入居時|データ提出|料$")
SOLID = re.compile(r"錠|カプセル|ｶﾌﾟｾﾙ")
NOT_SOLID = re.compile(r"シロップ|液|注|散|顆粒|ゼリー|細粒|軟膏|クリーム|テープ|パップ|貼付|吸入|点眼|坐剤")


def clinical(data_sec):
    """手術・検査・処置など、医療行為そのものの項目だけ残す（加算・入院料・管理料などの事務的な算定項目を除く）。"""
    keep = {c for c, v in data_sec["pref"].items() if not ADMIN.search(nk(v[0]))}
    return {"pref": {c: v for c, v in data_sec["pref"].items() if c in keep},
            "age": {c: v for c, v in data_sec["age"].items() if c in keep}}


def drug_classes(data_sec):
    """飲み薬の錠剤・カプセルだけを、薬効分類ごとに合計する（銘柄ごとの差＝卸や採用品の違いを消すため）。"""
    out = {"pref": {}, "age": {}}
    for kind in ("pref", "age"):
        for code, (name, cat, vals) in data_sec[kind].items():
            n = nk(name)
            if not cat or not SOLID.search(n) or NOT_SOLID.search(n):
                continue
            if cat not in out[kind]:
                out[kind][cat] = [cat, "飲み薬（錠剤・カプセルの錠数）", defaultdict(float)]
            for k, v in vals.items():
                out[kind][cat][2][k] += v
    return out


def run():
    n, page = latest_page()
    oc.log("第%d回 NDBオープンデータ" % n, page)
    files = data_files(page)
    oc.log("files", len(files))
    data = load_ndb(files)
    pop, pop_url, pop_when = population()
    ika = scr(clinical(data["ika"]), pop)
    drug = scr(drug_classes(data["drug"]), pop)
    oc.check(len(ika) > 100 and len(drug) > 30, "計算できた項目が少なすぎます(医科%d, 薬%d)" % (len(ika), len(drug)))
    # 検算：補正後の全国の標準化比の中央値は100前後のはず
    import statistics
    med = statistics.median(v for x in ika for v in x["scr"].values())
    oc.check(70 < med < 130, "標準化比の分布が想定外です（中央値%.1f）" % med)

    def row(x):
        return {"name": x["name"], "cat": x["cat"], "ratio": x["ratio"], "top5": x["top5"], "low5": x["low5"],
                "max_pref": x["max_pref"], "max": x["max"], "min_pref": x["min_pref"], "min": x["min"], "total": x["total"]}
    cols = [{"key": "name", "label": "項目", "label_en": "Item"}, {"key": "ratio", "label": "多い5県÷少ない5県（倍）", "label_en": "Top 5 / bottom 5 (x)", "type": "num", "fmt": "1", "bar": True},
            {"key": "top5", "label": "多い5県", "label_en": "Top 5"}, {"key": "low5", "label": "少ない5県", "label_en": "Bottom 5"},
            {"key": "max_pref", "label": "最も多い県", "label_en": "Highest"}, {"key": "max", "label": "標準化比", "label_en": "Index", "type": "num"},
            {"key": "min_pref", "label": "最も少ない県", "label_en": "Lowest"}, {"key": "min", "label": "標準化比 ", "label_en": "Index ", "type": "num"},
            {"key": "cat", "label": "分類", "label_en": "Category"}, {"key": "total", "label": "全国の件数", "label_en": "Total count", "type": "num"}]
    period = "第%d回NDBオープンデータ" % n
    meth = ("%sの『都道府県別』『性・年齢別』の件数と、住民基本台帳の都道府県別・男女別・年齢階級別人口（%s）を使い、"
            "間接法で年齢・男女の構成を補正した標準化比（全国＝100）を計算しました。年齢は85歳以上をまとめています。"
            "全国の件数が%d件以上の項目について、期待件数が%d件以上の県だけで比べ、%d県以上で計算できた項目を載せています。"
            "県の差＝標準化比が高い5県の平均 ÷ 低い5県の平均（1県だけの極端な値に左右されないように）。手術・検査などは、加算・入院料・管理料などの事務的な算定項目を除いています。薬は銘柄ごとではなく、飲み薬の錠剤・カプセルの錠数を薬効分類ごとに合計しました（各分類の上位の品目のみ公表されています）。都道府県は医療機関の所在地です。" % (period, pop_when, MIN_TOTAL, MIN_EXP, MIN_PREFS))
    meth_en = ("Official NDB Open Data (%s, counts by prefecture and by sex/age) combined with resident population by prefecture, sex and age. "
               "Indirectly age- and sex-standardised ratios (national = 100). Max/min = highest prefecture's ratio divided by the lowest. "
               "Prefecture = location of the medical institution." % period.replace("第", "Round ").replace("回NDBオープンデータ", ""))
    R = []
    ik = sorted(ika, key=lambda x: -x["ratio"])
    R.append({"id": "ika", "tab": "手術・検査など", "tab_en": "Procedures", "title": "県によって何倍も違う手術・検査・治療",
              "title_en": "Procedures with the largest gaps between prefectures", "desc": "年齢構成を補正しても、多い5県と少ない5県で何倍違うか。",
              "rows": [row(x) for x in ik[:1500]], "columns": cols, "method": meth, "method_en": meth_en,
              "share_label": "name", "share_value": "ratio", "trend": oc.trend(ik, "max_pref", 50, "項目（最も多い県）", "項目")})
    dg = sorted(drug, key=lambda x: -x["ratio"])
    R.append({"id": "drug", "tab": "薬", "tab_en": "Drugs", "title": "県によって何倍も違う薬（飲み薬の錠数・薬効分類別）",
              "title_en": "Drugs with the largest gaps between prefectures", "desc": "飲み薬の錠剤・カプセルの錠数を薬効分類ごとに合計。年齢構成を補正済み。",
              "rows": [row(x) for x in dg[:1500]], "columns": cols, "method": meth, "method_en": meth_en,
              "share_label": "name", "share_value": "ratio", "trend": oc.trend(dg, "max_pref", 30, "分類（最も多い県）", "分類")})
    ch = []
    for lab, pat in CHUMOKU:
        hits = [x for x in ika + drug if re.search(pat, nk(x["name"]) + " " + nk(x["cat"]))]
        if not hits:
            continue
        big = max(hits, key=lambda x: x["total"])     # 代表として件数が最も多い項目
        ch.append(dict(row(big), topic=lab))
    oc.check(len(ch) >= 8, "注目項目の照合が少なすぎます(%d)" % len(ch))
    ch.sort(key=lambda x: -x["ratio"])
    R.insert(0, {"id": "chumoku", "tab": "身近な医療", "tab_en": "Everyday care", "title": "身近な医療の県による差",
                 "title_en": "Everyday medical care: gaps between prefectures", "desc": "白内障の手術、胃カメラ、睡眠薬など、身近な項目ごとに件数が最も多い代表的な項目で比べました。",
                 "rows": ch, "method": meth, "method_en": meth_en, "share_label": "topic", "share_value": "ratio",
                 "columns": [{"key": "topic", "label": "医療", "label_en": "Care"}] + cols})
    pr = []
    allx = ika + drug
    for p in oc.PREF:
        hi = [x for x in allx if x["scr"].get(p, 0) >= 200]
        lo = [x for x in allx if p in x["scr"] and x["scr"][p] <= 50]
        top = max((x for x in allx if p in x["scr"]), key=lambda x: x["scr"][p])
        pr.append({"pref": p, "hi": len(hi), "lo": len(lo), "top": top["name"], "top_v": top["scr"][p]})
    pr.sort(key=lambda x: -(x["hi"] + x["lo"]))
    R.append({"id": "pref", "tab": "都道府県別", "tab_en": "By prefecture", "title": "全国平均から大きく外れた医療が多い都道府県",
              "title_en": "Prefectures furthest from the national norm", "desc": "標準化比が200以上（全国の2倍以上）または50以下（半分以下）の項目の数。",
              "rows": pr, "method": meth, "method_en": meth_en, "share_label": "pref", "share_value": "hi",
              "columns": [{"key": "pref", "label": "都道府県", "label_en": "Prefecture"},
                          {"key": "hi", "label": "全国の2倍以上", "label_en": "2x+ national", "type": "num", "bar": True},
                          {"key": "lo", "label": "全国の半分以下", "label_en": "Half or less", "type": "num"},
                          {"key": "top", "label": "最も全国より多い項目", "label_en": "Most over-used item"},
                          {"key": "top_v", "label": "標準化比", "label_en": "Index", "type": "num"}]})
    top = ch[0]
    meta = {"data_period": period,
            "headline": "%sは、多い5県（%s）が少ない5県の%.1f倍（年齢構成を補正後）。" % (top["topic"], top["top5"], top["ratio"]),
            "headline_en": "%s: the top 5 prefectures use it %.1fx as often as the bottom 5, after age adjustment." % (top["name"], top["ratio"]),
            "stats": [{"label": "比べた手術・検査など", "label_en": "Procedures compared", "value": len(ika), "unit": "項目"},
                      {"label": "比べた薬の種類（薬効分類）", "label_en": "Drug classes compared", "value": len(drug), "unit": "分類"},
                      {"label": "多い5県と少ない5県で2倍以上違う項目", "label_en": "Items with a 2x+ gap", "value": sum(1 for x in allx if x["ratio"] >= 2), "unit": "項目"}],
            "sources": [{"name": period, "org": "厚生労働省", "url": page, "license": "NDBオープンデータ（出典明記で利用可）"},
                        {"name": "住民基本台帳に基づく人口（都道府県別・年齢階級別）", "org": "総務省", "url": pop_url, "license": "政府標準利用規約（第2.0版）"}]}
    search = []
    for x in sorted(allx, key=lambda x: -x["total"])[:3000]:
        s3 = sorted(x["scr"].items(), key=lambda kv: -kv[1])
        search.append({"n": x["name"], "s": x["cat"], "k": [["多い5県÷少ない5県", "%.1f倍" % x["ratio"]], ["多い県", "、".join("%s %d" % kv for kv in s3[:3])],
                                                              ["少ない県", "、".join("%s %d" % kv for kv in s3[-3:])]]})
    for p in oc.PREF:
        mine = sorted((x for x in allx if p in x["scr"]), key=lambda x: -x["scr"][p])
        search.append({"n": p, "s": "全国より多い項目", "k": [[x["name"], "%d" % x["scr"][p]] for x in mine[:5]]})
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
