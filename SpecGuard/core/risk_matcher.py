"""Deterministic taxonomy risk matcher & two-tier Rel. Test Plan coverage analyzer."""

from __future__ import annotations

import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from typing import Any

from .bom_parser import parse_workbook

_MISSING = {"", "-", "/", "—", "n/a", "na", "none", "tbd", "tbc", "無", "无", "待定", "#n/a"}

# ---------------------------------------------------------------------------
# Color & Category Detection Patterns (NEVER uses drawing-number prefixes!)
# ---------------------------------------------------------------------------

_LIGHT_COLOR_RE = re.compile(
    r"(?:white|ivory|cream|beige|blanc|silver|gold|champagne|mint|pink|lilac|yellow|"
    r"light|bright|pastel|clear|transparen|semi-?trans|translucent|"
    r"淺色|浅色|亮色|白色|米白|米色|乳白|鮮豔|鲜艳|半透明|透明|淺|白|粉|淡)",
    re.I,
)
_DARK_COLOR_RE = re.compile(
    r"(?:black|blk|charcoal|dark|navy|burgundy|cabernet|espresso|graphite|"
    r"深色|黑色|黑|深灰|深藍|藏青|酒紅)",
    re.I,
)
_BRIGHT_NON_BLACK_RE = re.compile(
    r"(?:red|blue|green|mint|pink|lilac|purple|orange|yellow|gold|silver|white|"
    r"transparen|translucent|clear|pantone|pms|coloro|鮮豔|亮色|半透明|透明|紅|藍|綠|粉|黃|紫|白)",
    re.I,
)

# Material & Part Taxonomy Regexes
_PLASTIC_TYPE_RE = re.compile(r"(?:plastic|rubber|elastomer|塑膠|塑胶|橡膠|橡胶|矽膠|硅胶)", re.I)
_PLASTIC_MAT_RE = re.compile(
    r"(?:pc\s*[+/]\s*abs|\babs\b|\bpc\b|polycarbonate|pa66|pa6|\bpa\b|nylon|polyamide|"
    r"pmma|pom|pbt|pps|\bpvc\b|tpu|tpe|tpee|lsr|silicone|silicon|rubber|nbr|epdm|"
    r"\bpp\b|asa|pet\b|pcr\d*%?|\bgf\b|g30|cf30|玻纖|玻璃纖維|塑料|塑膠|樹酯|樹脂|elastomer|shore\s*\d+)",
    re.I,
)
_PLASTIC_FINISH_RE = re.compile(
    r"(?:\biml\b|\bncvm\b|\blds\b|噴漆|噴塗|喷漆|喷涂|paint|uv\s*coat|uv\s*固化|uv\s*油墨|uv\s*ink|"
    r"油墨|\bink\b|移印|絲印|丝印|pad\s*print|silk\s*screen|pu\s*漆|pu漆|"
    r"手感漆|彈性漆|皮革漆|啞光|哑光|vdi\s*-?\s*\d+|spi\s*-?\s*[a-d]\d|hmt\d*|雷雕|雙色射出|two-?shot|insert\s*mould)",
    re.I,
)

_METAL_TYPE_RE = re.compile(r"(?:metal|magnet|spring|screw|金屬|金属|磁鐵|磁铁|彈簧|弹簧|螺絲|螺丝)", re.I)
_METAL_MAT_RE = re.compile(
    r"(?:sus\s*\d+|stainless|不鏽鋼|不锈钢|brass|黃銅|黄铜|鈹銅|铍铜|becu|c6801|c3604|c46500|"
    r"copper|\bcu\b|銅(?!色)|铜(?!色)|alumini?um|\bal\s*\d{4}\b|鋁|铝|carbon\s*steel|high\s*carbon|碳鋼|高碳鋼|琴鋼線|"
    r"\bsteel\b|鋼|钢|\bn(?:35|38|40|42|45|48|50|52)\b|ndfeb|釹鐵硼|zinc|titanium|鈦|nickel|\bni\b)",
    re.I,
)
_METAL_NAME_RE = re.compile(
    r"(?:pogo\s*pin|solid\s*pin|contact[\s_]*pin|metal\s*pin|magnet|磁鐵|磁铁|"
    r"spring|彈簧|弹簧|\bscrews?\b|螺絲|螺丝|\bnut\b|\bbolt\b|yoke|pivot\s*pin|stop\s*pin|shielding)",
    re.I,
)

_LEATHER_TYPE_RE = re.compile(r"(?:leather|pleather|fabric|mesh|cloth|textile|皮革|編織|布料|網布|网布)", re.I)
_LEATHER_MATERIAL_RE = re.compile(
    r"(?:leather|pleather|pu\s*leather|protein\s*leather|pu\s*皮|面皮|掛皮|青蛙皮|fabric|mesh|cloth|textile|woven|knit|"
    r"saati|皮革|人造皮|編織|織物|網布|网布|絨布)",
    re.I,
)
_LEATHER_PART_NAME_RE = re.compile(
    r"(?:ear\s*pad|earpad|headband\s*pad|cushion)",
    re.I,
)

_PKG_RE = re.compile(
    r"(?:packag|pkg|pallet|carton|gift\s*box|color\s*box|sleeve|pulp\s*tray|"
    r"紙箱|纸箱|彩盒|紙托|纸托|紙塑|纸塑|包材|包裝|包装|托盤|棧板|說明書|manual|insert\s*card)",
    re.I,
)

_CABLE_CONN_RE = re.compile(
    r"(?:cable|wire\b|cord\b|usb[\s-]*c?|type[\s-]*c|connector|receptacle|dongle|audio\s*jack|"
    r"線材|线材|連接器|连接器|接頭|接头|插頭|插头|傳輸線|充電線)",
    re.I,
)
_NON_CONN_GUARD_RE = re.compile(
    r"(?:sponge|foam|\beva\b|海綿|海棉|泡棉|\bfpc\b|軟板|软板|保護膜|protective|"
    r"dust\s*plug|dust\s*cover|port\s*plug|port\s*cover|rubber\s*plug|silicone\s*plug|"
    r"\b(?:dust|port|rubber|silicone|protective)\s*cap\b|防塵塞|防水塞|保護蓋|膠塞)",
    re.I,
)
_SILVER_PLATING_RE = re.compile(
    r"(?:\bag\b|鍍銀|镀银|含銀|銀電鍍|電鍍銀|silver(?!\s*(?:paint|coat|ink|lacquer|漆|色)))",
    re.I,
)
_GOLD_PLATING_RE = re.compile(
    r"(?:真金|鍍金|镀金|gold[\s-]*plat|real[\s-]*gold|hard[\s-]*gold|soft[\s-]*gold|electro[\s-]*gold)",
    re.I,
)

_PCB_FPC_BAT_RE = re.compile(r"(?:\bpcb\b|\bpcba\b|\bfpc\b|flex\s*circuit|軟板|软板|battery|batt\b|coin\s*cell|pouch\s*cell|電池|电池)", re.I)
_NON_PCB_GUARD_RE = re.compile(
    r"(?:frame|cover|door|seal|rubber|psa|foam|tape|film|shield|bracket|holder|protective|保護膜|mask|stenc|遮蔽|貼紙)",
    re.I,
)

_SWITCH_RE = re.compile(r"(?:tact\s*switch|slide\s*switch|toggle\s*switch|micro\s*switch|dip\s*switch|撥動開關|微動開關|開關|开关)", re.I)

_AUX_ADHESIVE_RE = re.compile(
    r"(?:silicone|silicon|矽膠|硅胶|psa|adhesive|tape|glue|sealant|雙面膠|背膠|密封膠|點膠|黏著劑|gasket|\b3m\b|\btesa\b)",
    re.I,
)

_EE_RE = re.compile(
    r"(?:\bled\b|mini\s*led|rgb\s*led|ir\s*sensor|rf\s*switch|降噪\s*ic|anc\s*ic|\bmcu\b|"
    r"bluetooth|\bptc\b|varistor|\bmlcc\b|\bdiode\b|\besd\b|capacitor|resistor|inductor|transistor|mosfet)",
    re.I,
)

# ---------------------------------------------------------------------------
# Test Concept Equivalence Map (Checklist suggested_tests <-> Test Plan cols)
# ---------------------------------------------------------------------------

_TEST_CONCEPTS: dict[str, tuple[str, ...]] = {
    "high_temp": ("高溫儲存", "高溫測試", "高溫老化", "高溫負載", "高溫保持", "high temperature storage", "高溫濕度", "高溫退磁"),
    "low_temp": ("低溫儲存", "低溫測試", "低溫擴張", "低溫衝擊", "低溫放電", "低溫操作", "low temperature"),
    "humidity": ("高濕儲存", "高溫高濕", "濕度儲存", "高溫濕度", "叢林測試", "humidity", "moisture"),
    "thermal_shock": ("冷熱衝擊", "溫度衝擊", "熱衝擊", "溫度循環", "thermal shock", "temperature cycle"),
    "uv_solar": ("quv", "uv測試", "uv 測試", "紫外線", "氙弧燈", "太陽輻射", "solar", "xenon"),
    "chemical": ("耐化學", "化學品", "化學應力", "酒精", "清潔測試", "皮脂", "唇膏", "油脂測試", "溶劑"),
    "mek_rub": ("mek",),
    "sweat": ("汗液", "人工汗液", "手掌排汗", "汗漬", "perspiration", "sweat"),
    "abrasion": ("耐磨", "耐磨擦", "rca", "磨損", "摩擦色牢度", "摩擦測試", "馬丁代爾"),
    "scratch_hardness": ("耐刮", "損傷測試", "硬度計", "knoop", "vickers", "scratch"),
    "pencil_hardness": ("鉛筆硬度", "pencil"),
    "boiling_adhesion": ("水煮百格",),
    "adhesion": ("百格", "膠帶附著力", "膠帶測試", "附著力", "cross-cut", "cross cut"),
    "salt_spray": ("鹽霧", "cass", "醋酸鹽霧", "salt spray"),
    "drop_impact": ("落摔", "跌落", "落球", "drop", "impact"),
    "pull_force": ("拉力", "推拉力", "插拔", "拉拔", "推力", "剪切力", "剝離力", "耳套拉力", "耳套拆裝", "保持力"),
    "torque": ("扭力", "破壞扭力", "扭轉"),
    "airtight": ("氣密", "紅墨水", "螢光劑", "airtight", "leak"),
    "color": ("色差", "限度樣", "對色", "同色異譜", "color"),
    "magnet": ("磁通量", "退磁", "磁性"),
    "dyne": ("達因", "表面張力", "dyne"),
    "flammability": ("ul 黃卡", "ul94", "燃燒"),
    "mfi": ("熔融指數", "mfi"),
    "moisture_content": ("含水率",),
    "compression": ("壓縮", "回彈", "偏擺", "磁滯"),
    "bending": ("彎折", "耐折", "mit", "搖擺", "捲曲"),
    "electrical": ("阻抗", "導通", "tdr", "眼圖", "漏電流", "荷電", "循環壽命", "功能測試", "性能"),
    "gas_corrosion": ("硫化", "so2", "硝酸蒸氣", "電化學遷移", "電遷移"),
    "phenol_yellowing": ("酚黃變",),
    "mold_flow": ("模流分析", "灰分", "dsc", "切片", "x-ray", "xrf", "icp-oes", "eds"),
    "h2_embrittlement": ("氫脆", "壓平/纏繞"),
    "noise": ("異音",),
    "vibration": ("振動", "防鬆脫"),
}


# Short ASCII abbreviations that must match as whole tokens (e.g. 'mit' must not fire on limit/permit/submit)
_BOUNDED_KW = {"mit", "rca", "mek", "dsc", "xrf", "eds", "mfi", "tdr", "cass", "so2"}

# Planned-test names too generic to prove coverage of any specific requirement
_GENERIC_TEST_WORDS = {"測試", "试验", "試驗", "驗證", "檢測", "test", "tests"}


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return " ".join(unicodedata.normalize("NFKC", str(text)).casefold().split())


def _kw_in(kw: str, text: str) -> bool:
    if kw in _BOUNDED_KW:
        return re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", text) is not None
    return kw in text


def _test_concepts(text: str) -> set[str]:
    nt = _norm(text)
    if not nt:
        return set()
    found: set[str] = set()
    for concept, kws in _TEST_CONCEPTS.items():
        if concept == "adhesion" and "水煮" in nt:
            continue
        if any(_kw_in(kw, nt) for kw in kws):
            found.add(concept)
    return found


def _split_suggested_tests(raw: str) -> list[str]:
    if not raw or not raw.strip():
        return []
    out: list[str] = []
    for line in raw.splitlines():
        cleaned = re.sub(r"^\s*\d+[\.\)、]\s*", "", line).strip()
        if cleaned and _norm(cleaned) not in _MISSING:
            out.append(cleaned)
    return out


def _evaluate_test_coverage(suggested_tests_raw: str, planned_tests: list[str]) -> tuple[list[str], list[str]]:
    req_lines = _split_suggested_tests(suggested_tests_raw)
    if not req_lines:
        return [], []

    planned_norm = [_norm(t) for t in planned_tests if t]
    planned_concepts: set[str] = set()
    for pt in planned_tests:
        planned_concepts.update(_test_concepts(pt))

    covered: list[str] = []
    missing: list[str] = []
    for req in req_lines:
        req_n = _norm(req)
        req_c = _test_concepts(req)
        direct_hit = any(
            req_n in pn or pn in req_n
            for pn in planned_norm
            if len(pn) >= 2 and pn not in _GENERIC_TEST_WORDS
        )
        concept_hit = bool(req_c & planned_concepts)
        if direct_hit or concept_hit:
            covered.append(req)
        else:
            missing.append(req)
    return covered, missing


def _detect_part_categories(part: dict[str, Any]) -> set[str]:
    """Strictly align part to Checklist categories using Type/Material/Finish/Name (no drawing prefixes)."""
    ptype = _norm(part.get("part_type", ""))
    mat = _norm(part.get("material_spec", ""))
    fin = _strip_finish_template_labels(part.get("finish_process", ""))
    name = _norm(part.get("part_name", ""))
    sheet = _norm(part.get("sheet", ""))

    cats: set[str] = set()

    # 1. Explicit Type check first
    is_explicit_plastic = bool(_PLASTIC_TYPE_RE.search(ptype))
    is_explicit_metal = bool(_METAL_TYPE_RE.search(ptype))
    is_aux = "auxiliary" in ptype or "aux" == ptype

    if is_explicit_plastic:
        cats.add("塑膠橡膠")
    if is_explicit_metal:
        cats.add("金屬")
    if _LEATHER_TYPE_RE.search(ptype) or sheet == "mesh":
        cats.add("皮革編織品")
    if _PKG_RE.search(ptype) or _PKG_RE.search(name):
        cats.add("包裝")
    is_silicone_plug_like = bool(
        re.search(r"(?:silicone|silicon|lsr|rubber|矽膠|硅胶|橡膠|橡胶)", mat)
        and not re.search(r"(?:cable|wire\b|cord\b|connector|receptacle|dongle|audio\s*jack|線材|线材|連接器|连接器|傳輸線|充電線)", name)
    )
    is_non_conn = bool(_NON_CONN_GUARD_RE.search(name))
    if is_non_conn and re.search(r"\b(?:connector|receptacle)\b", name) and not re.search(
        r"(?:sponge|foam|\beva\b|海綿|海棉|泡棉|\bfpc\b|軟板|软板|保護膜)", name
    ):
        is_non_conn = False
    if _CABLE_CONN_RE.search(ptype) or (
        _CABLE_CONN_RE.search(name)
        and not is_explicit_plastic
        and not is_aux
        and not is_non_conn
        and not is_silicone_plug_like
    ):
        cats.add("線材接頭")
    if "switch" in ptype or (_SWITCH_RE.search(name) and not is_explicit_plastic and not is_aux):
        cats.add("Switch")

    # PCB / FPC / Battery (guard against plastic battery frames / PSA tapes / silicone masks)
    if re.search(r"(?:\bpcb\b|\bpcba\b|\bfpc\b|\bbattery\b|\bcell\b|電池|軟板)", ptype):
        cats.add("PCB.FPC")
    elif not is_explicit_plastic and not is_explicit_metal and not is_aux:
        if (
            _PCB_FPC_BAT_RE.search(name)
            and not _NON_PCB_GUARD_RE.search(name)
            and not re.search(r"(?:silicone|silicon|rubber|\bupe\b|\b3m\b)", mat)
        ):
            cats.add("PCB.FPC")

    # EE components (MUST use word boundaries so 'plastic' does not match 'ic'!)
    if re.search(r"(?:\bee\b|\belectronic\b|\bic\b|\bled\b|\bsensor\b|\bdiode\b|\bmlcc\b|\bptc\b|\bvaristor\b|電子)", ptype):
        cats.add("EE")
    elif not is_explicit_plastic and not is_explicit_metal and not is_aux:
        if _EE_RE.search(name) and not _NON_PCB_GUARD_RE.search(name):
            cats.add("EE")

    is_plastic_mat = bool(_PLASTIC_MAT_RE.search(mat))
    is_metal_mat = bool(_METAL_MAT_RE.search(mat))
    is_elastomer_seal = bool(re.search(r"(?:o-?ring|eartip|earfin|ear\s*sr|gasket|防水圈|密封圈)", name))

    # Leather / Fabric / Mesh from name/material (never trigger from 'cushion'/'pad' on explicit Plastic/Metal parts)
    if _LEATHER_MATERIAL_RE.search(mat) or _LEATHER_MATERIAL_RE.search(name):
        if not ("漆" in fin and "leather" not in mat and "mesh" not in name and "皮" not in name):
            if not (is_explicit_plastic and not _LEATHER_MATERIAL_RE.search(mat) and "mesh" not in name):
                cats.add("皮革編織品")
    elif _LEATHER_PART_NAME_RE.search(name):
        if not is_explicit_plastic and not is_explicit_metal and not is_aux and not is_plastic_mat and not is_metal_mat:
            cats.add("皮革編織品")

    # Metal inference when not explicit plastic/aux or elastomer/plastic resin without metal material
    if _METAL_NAME_RE.search(name) and not is_explicit_plastic and not (is_elastomer_seal and not is_metal_mat) and not (is_plastic_mat and not is_metal_mat):
        cats.add("金屬")
    elif not is_explicit_plastic and not is_aux and is_metal_mat:
        cats.add("金屬")
    elif not is_explicit_plastic and ("陽極" in fin or "anodiz" in fin):
        cats.add("金屬")

    # Plastic / Rubber inference when not explicit metal/aux
    if not is_explicit_metal and (is_plastic_mat or _PLASTIC_FINISH_RE.search(fin) or is_elastomer_seal):
        cats.add("塑膠橡膠")
    elif not cats and any(w in name for w in ("o-ring", "oring", "housing", "cover", "bezel", "button", "eartip", "earfin", "ear sr", "nozzle", "slider", "fork", "cup", "lens", "knob", "wheel")):
        cats.add("塑膠橡膠")

    # Auxiliary protective films / PSA / foam
    if is_aux and ("保護膜" in name or "film" in name or "foam" in name or "psa" in name or "pet" in mat):
        if is_plastic_mat or "film" in name or "保護膜" in name:
            cats.add("塑膠橡膠")

    # (9) 輔材/膠黏劑: silicone sealants / gaskets / PSA / adhesive tapes
    if (is_aux and _AUX_ADHESIVE_RE.search(f"{name} {mat} {fin}")) or re.search(
        r"(?:adhesive|sealant|silicone\s*tape|silicone\s*pad|silicone\s*gasket|矽膠墊|矽膠膠帶|密封膠|背膠|雙面膠|(?<![\d.])3m\b|\btesa\b)",
        f"{name} {mat}",
        re.I,
    ):
        cats.add("輔材/膠黏劑")

    return cats


_TEMPLATE_PREFIX_RE = re.compile(
    r"^(?:texture紋路|panting/coating噴塗/塗層|painting/coating噴塗/塗層|print印刷|process製程|"
    r"texture|panting/coating|painting/coating|print|process|finish)\s*[：:]\s*(.*)$",
    re.I,
)


def _strip_finish_template_labels(raw_fin: str) -> str:
    """Remove empty Test Plan template labels like 'Panting/Coating噴塗/塗層：' while keeping real values."""
    if not raw_fin:
        return ""
    kept: list[str] = []
    for line in str(raw_fin).splitlines():
        s = line.strip()
        if not s:
            continue
        m = _TEMPLATE_PREFIX_RE.match(s)
        if m:
            val = m.group(1).strip()
            if val and _norm(val) not in _MISSING and not val.lower().rstrip(":") in ("texture", "na", "n/a"):
                kept.append(val)
        else:
            kept.append(s)
    return _norm(" ".join(kept))


def _has_painting_finish(fin: str) -> bool:
    if not fin or _norm(fin) in _MISSING:
        return False
    cleaned = re.sub(r"外觀保護膜|保护膜|protective\s*film", "", fin, flags=re.I)
    if "off tool" in cleaned or "off-tool" in cleaned or "取消外觀噴涂" in cleaned or "取消外观喷涂" in cleaned or "取消外觀噴塗" in cleaned:
        if not re.search(
            r"(?:兩塗兩烤|两涂两烤|一塗一烤|一涂一烤|pu\s*漆|pu漆|uv\s*coat|uv\s*固化|uv\s*油墨|uv\s*ink|uvdh|"
            r"油墨|\bink\b|移印|絲印|丝印|網印|网印|印刷|pad\s*print|silk\s*screen|手感油|噴塗|喷涂|噴漆|喷漆|painted)",
            cleaned,
        ):
            return False
    return bool(re.search(
        r"(?:噴漆|噴塗|喷漆|喷涂|painted|painting|coating|uv\s*固化|uv\s*油墨|uv\s*ink|uvdh|"
        r"油墨|\bink\b|移印|絲印|丝印|網印|网印|印刷|pad\s*print|silk\s*screen|pu\s*漆|pu漆|"
        r"手感漆|手感油|彈性漆|皮革漆|兩塗兩烤|两涂两烤|一塗一烤|一涂一烤|底漆|面漆|ncvm|\blds\b)",
        cleaned,
    ))


def _is_light_color(color: str, mat: str) -> bool:
    return bool(_LIGHT_COLOR_RE.search(color) or _LIGHT_COLOR_RE.search(mat))


def _is_dark_color(color: str, mat: str) -> bool:
    return bool(_DARK_COLOR_RE.search(color) or _DARK_COLOR_RE.search(mat))


def _match_part_to_item(
    part: dict[str, Any],
    part_cats: set[str],
    item: dict[str, Any],
) -> tuple[bool, int, int, list[str]]:
    """Return (matched, score, specific_dims, reasons) for a single part vs checklist item."""
    sn = item["sn"]
    cat = item["category_name"]
    name = _norm(part.get("part_name", ""))
    mat = _norm(part.get("material_spec", ""))
    fin = _strip_finish_template_labels(part.get("finish_process", ""))
    color = _norm(part.get("color", ""))
    ptype = _norm(part.get("part_type", ""))
    blob = f"{name} {mat} {fin} {color} {ptype}"

    if (
        sn == "5-11"
        and "金屬" in part_cats
        and re.search(r"(?:pogo|charg.*(?:pin|port|contact))", blob)
        and not re.search(r"(?:cover|bezel|trim|ring|裝飾|飾環|保護蓋)", name)
    ):
        return True, 3, 2, ["帶電汗液電解腐蝕與枝晶微短路 (ECM) 風險"]
    if cat not in part_cats:
        return False, 0, 0, []

    reasons: list[str] = []
    dims = 0

    # ------------------------------------------------------------------
    # (1) 金屬
    # ------------------------------------------------------------------
    if cat == "金屬":
        is_pogo = bool(re.search(r"pogo|頂針", blob))
        is_pin = bool(re.search(r"(?:solid\s*pin|metal\s*pin|contact[\s_]*pin|\bpin\b)", name)) and "pivot" not in name and "stop" not in name
        is_magnet = bool(re.search(r"(?:magnet|磁鐵|磁铁|ndfeb|\bn(?:35|38|40|42|45|48|50|52)\b)", blob))
        is_spring = bool(re.search(r"(?:spring|彈簧|弹簧|彈片)", blob))
        is_screw = bool(re.search(r"(?:\bscrews?\b|螺絲|螺丝|\bbolt\b)", blob)) and not re.search(r"(?:o-?ring|silicone|silicon|rubber|lsr)", blob)
        is_brass = bool(re.search(r"(?:brass|黃銅|黄铜|c3604|c6801|c46500)", blob)) or (re.search(r"\bcu\b", mat) and is_pin)
        is_becu = bool(re.search(r"(?:鈹銅|铍铜|becu|c17200)", blob))
        is_plated = bool(re.search(r"(?:鍍|镀|plat|nickel|\bgold\b|\bau\b|\bni\b|\bag\b|\bzn\b|pvd|鈍化|钝化|cu\d|pd\d)", fin))
        is_al_anodize = bool(re.search(r"(?:陽極|阳极|anodiz)", fin)) or (
            bool(re.search(r"(?:alumini?um|\bal\s*\d{4}\b|鋁|铝)", mat)) and bool(fin and fin not in _MISSING)
        )

        if sn in ("1-1", "1-2"):
            if is_pogo:
                return True, 2, 2, ["零件符合 Pogo Pin", "金屬電鍍/彈力接觸檢核"]
            return False, 0, 0, []
        if sn == "1-3":
            if is_pogo and is_brass:
                return True, 3, 3, ["零件符合 Pogo Pin", "材質符合黃銅"]
            return False, 0, 0, []
        if sn == "1-4":
            if is_pogo and (is_brass or is_becu):
                return True, 3, 3, ["零件符合 Pogo Pin", "材質符合黃銅/鈹銅"]
            return False, 0, 0, []
        if sn == "1-5":
            if is_pogo or (is_pin and is_plated):
                return True, 2, 2, ["零件符合 Pogo Pin / 電鍍 Contact Pin 接觸對磨耗"]
            return False, 0, 0, []
        if sn == "1-6":
            if (is_pin or "clip" in name) and is_brass:
                return True, 2, 2, ["材質符合黃銅 (無鉛法規/加工檢核)"]
            return False, 0, 0, []
        if sn == "1-7":
            if is_pin and ("gold" in fin or re.search(r"\bau\b", fin) or "鍍金" in fin or "镀金" in fin):
                return True, 3, 3, ["零件符合 Contact/Metal Pin", "製程符合鍍金 (硬金/軟金檢查)"]
            return False, 0, 0, []
        if sn in ("1-8", "1-9", "1-10"):
            if (is_pin or (is_pogo and sn == "1-10")) and is_plated:
                return True, 2, 2, ["零件符合 Metal/Contact Pin", "製程符合電鍍"]
            return False, 0, 0, []
        if sn in ("1-11", "1-14", "1-15"):
            if is_magnet:
                reasons.append("零件符合磁鐵 (Magnet)")
                if is_plated:
                    reasons.append("具電鍍/表面塗層")
                return True, 2, 2, reasons
            return False, 0, 0, []
        if sn == "1-12":
            if is_magnet and _SILVER_PLATING_RE.search(fin):
                return True, 3, 2, ["零件符合磁鐵", "鍍層含銀 (Ag) 硫化/遷移風險"]
            return False, 0, 0, []
        if sn == "1-13":
            if is_magnet and re.search(r"(?:\bal\b|鋁|铝|鍍鋁|镀铝)", fin):
                return True, 3, 2, ["零件符合磁鐵", "鍍層含鋁 (Al) 附著力/耐蝕檢核"]
            return False, 0, 0, []
        if sn == "1-16":
            if is_spring and (re.search(r"(?:高碳鋼|琴鋼線|carbon\s*steel|swp|sk\d)", mat) or is_plated):
                return True, 2, 2, ["零件符合彈簧", "表面電鍍/高碳鋼氫脆風險"]
            return False, 0, 0, []
        if sn in ("1-17", "1-18", "1-19", "1-20"):
            if is_spring:
                if is_plated:
                    return True, 2, 2, ["零件符合彈簧 (Spring)", "具表面電鍍"]
                return True, 1, 1, ["零件符合彈簧 (Spring，非電鍍件僅確認機構特性)"]
            return False, 0, 0, []
        if sn in ("1-21", "1-22", "1-23", "1-24"):
            if is_screw:
                reasons.append("零件符合螺絲 (Screw)")
                if re.search(r"(?:碳鋼|不鏽鋼|sus|carbon\s*steel|scm)", mat) or is_plated:
                    reasons.append("材質/表面處理符合螺絲檢核")
                return True, 2, 2, reasons
            return False, 0, 0, []
        if sn in ("1-25", "1-26", "1-27", "1-28"):
            if is_al_anodize:
                if sn == "1-28" and not _GOLD_PLATING_RE.search(f"{fin} {mat}"):
                    return False, 0, 0, []
                return True, 2, 2, ["材質/製程符合鋁合金陽極外觀件"]
            return False, 0, 0, []
        # Rev T P0 Metal entries (1-29..1-32): SUS301/304/316 & low-carbon steel electroplated Ni
        is_stainless = bool(re.search(r"(?:sus\s*30[14]|sus\s*316|stainless|不鏽鋼|不锈钢)", mat))
        is_low_carbon_steel = bool(re.search(r"(?:低碳鋼|low[\s-]*carbon|spcc|spcd|secc|secd|sece|q235|\bsteel\b|鐵|鉄)", mat)) and not is_stainless and not re.search(r"(?:高碳鋼|琴鋼線|swp|scm)", mat)
        is_ni_plated = bool(re.search(r"(?:電鍍鎳|電鍍\s*ni|鍍鎳|镀镍|nickel|ni[\s-]*plat|\bni\b)", fin))
        is_headband_metal = bool(re.search(r"(?:headband|slider|arm\s*clip|armclip|yoke|fork|clip|頭帶|頭梁|滑軌)", name))
        is_cosmetic_metal = part.get("cosmetic_part") == "Y" or is_headband_metal or bool(re.search(r"(?:deco|cover|trim|ring|plate|band)", name))
        if sn == "1-29":
            if (is_stainless or is_ni_plated) and (is_cosmetic_metal or is_pogo or is_pin or is_magnet):
                return True, 3, 2, ["親膚不鏽鋼/鍍鎳金屬件鎳釋放量合規 (EN 1811:2023)"]
            if is_stainless or is_ni_plated:
                return True, 2, 2, ["含鎳不鏽鋼/電鍍鎳件鎳釋放量確認 (EN 1811:2023)"]
            return False, 0, 0, []
        if sn == "1-30":
            if re.search(r"(?:sus\s*301|301[\s-]*csp)", mat) or (is_stainless and is_headband_metal):
                return True, 3, 3, ["頭帶/滑軌不鏽鋼彈簧片疲勞與應力消除檢核"]
            return False, 0, 0, []
        if sn == "1-31":
            if is_stainless and not is_screw:
                return True, 2, 2, ["不鏽鋼件鈍化與氯離子應力腐蝕開裂 (SCC) 風險"]
            return False, 0, 0, []
        if sn == "1-32":
            if is_screw:
                return False, 0, 0, []
            if is_low_carbon_steel and is_ni_plated:
                return True, 3, 3, ["低碳鋼電鍍鎳耐蝕等級與針孔紅鏽風險 (ASTM B456 / ISO 1456)"]
            if is_low_carbon_steel and is_plated:
                return True, 2, 2, ["低碳鋼電鍍件耐蝕與膜厚檢核"]
            return False, 0, 0, []
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (2) 塑膠橡膠
    # ------------------------------------------------------------------
    if cat == "塑膠橡膠":
        coat_blob = f"{fin} {mat}"
        is_painted = _has_painting_finish(coat_blob)
        is_iml = bool(re.search(r"(?:\biml\b|in-?mold\s*label|模內裝飾|模內轉印)", coat_blob))
        is_ncvm = "ncvm" in coat_blob
        is_lds = bool(re.search(r"(?:\blds\b|laser\s*direct)", coat_blob))
        is_light = _is_light_color(color, mat)
        is_composite_leather = ("皮革編織品" in part_cats and "plastic" not in ptype and "rubber" not in ptype)
        is_rubber = bool(
            re.search(r"(?:rubber|橡膠|橡胶)", ptype)
            or re.search(r"(?:lsr|silicone|silicon|nbr|epdm|tpe\b|tpee|橡膠|矽膠|硅胶)", mat)
            or re.search(r"(?:o-?ring|eartip|earfin|ear\s*sr|seal|gasket|防水圈|密封)", name)
        )
        is_plastic_resin = (not is_composite_leather) and bool(
            "plastic" in ptype
            or re.search(r"(?:abs|pc\+abs|pc/abs|\bpc\b|polycarbonate|pa66|pa6|polyamide|nylon|pmma|pom|pbt|pps|pvc|tpu|pp\b|asa|pcr)", mat)
        )

        # Generic ALL/ALL/ALL items (2-1..2-5): fire cautiously per SPEC §5.3 #2
        if sn == "2-1":
            if is_plastic_resin or is_rubber:
                if "pcr" in mat or "回收" in mat or "再生" in mat:
                    return True, 2, 2, ["材質明確含 PCR/回收料規格"]
                if is_plastic_resin:
                    return True, 1, 1, ["塑膠件通用管控：水口料/回收料比對"]
            return False, 0, 0, []
        if sn == "2-2":
            if is_plastic_resin:
                if re.search(r"(?:\bfr\b|ul94|v-?0|v-?2|防火|阻燃)", mat) or re.search(r"(?:bat|power|housing|cup)", name):
                    return True, 2, 2, ["塑膠殼件/阻燃規格防火等級確認"]
                return True, 1, 1, ["塑膠件通用管控：防火等級要求"]
            return False, 0, 0, []
        if sn == "2-3":
            if is_plastic_resin:
                if re.search(r"(?:pa66|pa6|\bpa\b|nylon|polyamide|\bpc\b|pc\+abs|pc/abs|pbt|pet)", mat):
                    return True, 2, 2, ["吸濕性工程塑膠（PC/PA/PBT）含水率風險"]
                return True, 1, 1, ["塑膠件通用管控：含水率控制"]
            return False, 0, 0, []
        if sn == "2-4":
            if is_plastic_resin or is_rubber:
                if part.get("cosmetic_part") == "Y" or is_painted or re.search(r"(?:tpu|tpe|pc\b|abs)", mat):
                    return True, 2, 2, ["外觀/膚觸塑膠橡膠件耐化學品與汗液風險"]
                return True, 1, 1, ["塑膠橡膠通用管控：耐化學性確認"]
            return False, 0, 0, []
        if sn == "2-5":
            if (is_plastic_resin or is_rubber) and (
                part.get("cosmetic_part") == "Y" or is_light or re.search(r"(?:tpu|abs|pc\b|抗uv|uv劑)", mat)
            ):
                if is_light or re.search(r"(?:tpu|抗uv|uv劑)", mat):
                    return True, 2, 2, ["外觀/淺色或含抗UV劑物料紫外線黃變風險"]
                return True, 1, 1, ["外觀塑膠件紫外線老化黃變確認"]
            return False, 0, 0, []

        # Painting / NCVM / LDS (2-6..2-11)
        if sn == "2-6":
            if is_painted or is_ncvm or is_lds:
                tags = []
                if is_painted:
                    tags.append("噴塗/塗層製程")
                if is_ncvm:
                    tags.append("NCVM 電鍍/塗層附著力")
                if is_lds:
                    tags.append("LDS+噴塗遮蔽附著力")
                return True, 2, 2, tags
            return False, 0, 0, []
        if sn == "2-7":
            if is_painted or "油墨" in coat_blob or "ink" in coat_blob:
                return True, 2, 2, ["噴塗/油墨/印刷製程 VOC 法規要求"]
            return False, 0, 0, []
        if sn == "2-8":
            if re.search(r"(?:彈性漆|皮革漆|手感漆|手感油|soft[\s-]*touch|rubber\s*paint)", coat_blob):
                return True, 3, 2, ["製程符合彈性漆/皮革漆/手感油"]
            return False, 0, 0, []
        if sn == "2-9":
            if (is_painted or is_ncvm) and re.search(r"(?:\buv\b|uv\s*固化|uv\s*coat|uv\s*油墨|uv\s*ink|uvdh)", coat_blob):
                return True, 2, 2, ["製程符合 UV 固化漆/UV 塗層/UV 油墨/UVDH"]
            return False, 0, 0, []
        if sn == "2-10":
            has_pu_or_spray_matte = bool(
                re.search(r"(?:pu\s*漆|pu漆|一塗一烤|兩塗兩烤|两涂两烤|啞光漆|哑光漆)", coat_blob)
                or (
                    re.search(r"(?:噴漆|噴塗|喷漆|喷涂|painted|painting)", coat_blob)
                    and re.search(r"(?:啞光|哑光|matte|satin)", coat_blob)
                )
            )
            if has_pu_or_spray_matte:
                return True, 2, 2, ["製程符合 PU 漆/噴塗啞光塗層"]
            return False, 0, 0, []
        if sn == "2-11":
            if (is_painted or is_ncvm) and is_light:
                return True, 3, 3, ["製程符合噴塗/塗層", "淺色外觀色板耐候性風險"]
            return False, 0, 0, []

        # IML (2-12..2-16)
        if sn in ("2-12", "2-13", "2-14", "2-15", "2-16"):
            if is_iml:
                return True, 3, 2, ["製程符合 IML 模內裝飾"]
            return False, 0, 0, []

        # 2-17: PBT/PA66/POM/PPS + bright/light/translucent
        if sn == "2-17":
            if re.search(r"(?:pbt|pa66|pa6\b|pom|pps)", mat) and (
                _BRIGHT_NON_BLACK_RE.search(color) or is_light
            ):
                return True, 3, 2, ["半結晶工程塑膠 (PA66/POM/PBT/PPS) 搭配非黑色/亮色色差風險"]
            return False, 0, 0, []

        # 2-18: PVC
        if sn == "2-18":
            if re.search(r"\bpvc\b|聚氯乙烯", mat):
                return True, 3, 2, ["材質符合 PVC"]
            return False, 0, 0, []

        # 2-19..2-24: 結構件
        is_structural = (not is_rubber and not is_composite_leather) and bool(
            re.search(r"(?:housing|cover|cup|frame|plate|bezel|fork|slider|headband|hinge|buckle|hook|clip|pivot)", name)
        )
        if sn == "2-19":
            if not is_rubber and (re.search(r"(?:boss|\bscrews?\b|螺絲|螺柱)", blob) or (is_structural and "housing" in name)):
                return True, 2, 2, ["結構件螺絲柱/鎖附扭力檢核"]
            return False, 0, 0, []
        if sn == "2-20":
            if is_structural:
                return True, 2, 2, ["結構/外觀件結合線強度與落球/破壞風險"]
            return False, 0, 0, []
        if sn == "2-21":
            if re.search(r"(?:neckband|頸掛|項圈|lanyard)", blob):
                return True, 2, 2, ["頸掛結構件拉力/搖擺風險"]
            return False, 0, 0, []
        if sn == "2-22":
            if re.search(r"(?:snap|clip|hook|latch|buckle|hinge|卡扣|卡勾)", name) or (
                is_structural and re.search(r"(?:\bpom\b|\bpc\b|pc\+abs|pc/abs)", mat)
            ):
                return True, 2, 2, ["卡扣/高應力結構件潛變斷裂風險"]
            return False, 0, 0, []
        if sn == "2-23":
            if re.search(r"(?:insert|overmold|埋射|嵌件|螺母|nut\b)", blob):
                return True, 2, 2, ["埋射金屬件/嵌件應力開裂風險"]
            return False, 0, 0, []
        if sn == "2-24":
            if re.search(r"(?:slider|hinge|pivot|rail|track|shaft|bushing|fork|轉軸|滑軌|導軌)", name):
                return True, 2, 2, ["轉軸/滑軌結構件磨損與異音風險"]
            return False, 0, 0, []

        # 2-25..2-27: 頭戴零件
        is_headband = (not is_rubber and not is_composite_leather) and bool(
            re.search(r"(?:headband|fork|yoke|slider|頭戴|頭梁|頭帶)", name)
        )
        if sn == "2-25":
            if is_headband:
                return True, 2, 2, ["頭戴結構件低溫斷裂風險"]
            return False, 0, 0, []
        if sn == "2-26":
            has_gf = bool(re.search(r"(?:\bgf\b|\d+%?\s*gf\b|\bgf\s*\d{1,2}\b|\bg\d{2}\b|\bcf\d{2}\b|玻纖|玻璃纖維)", mat))
            if has_gf and (is_headband or is_structural or "earfin" in name or "eartip" in name):
                return True, 3, 3, ["含玻纖 (GF) 增強材質配向性橫向脆裂風險"]
            return False, 0, 0, []
        if sn == "2-27":
            if is_headband and re.search(r"(?:彈片|spring|metal|steel|insert)", blob):
                return True, 2, 2, ["頭戴金屬彈片+塑膠應力檢核"]
            return False, 0, 0, []

        # 2-28: 滾輪
        if sn == "2-28":
            if re.search(r"(?:\bwheel\b|\broller\b|\bscroll\b|\bknob\b|滾輪|撥輪|旋鈕)", name):
                return True, 2, 2, ["滾輪/旋鈕結構與手感壽命風險"]
            return False, 0, 0, []

        # 2-29..2-32: O-ring / Silicone / LSR / NBR
        is_oring = bool(re.search(r"(?:o-?ring|\bseal\b|gasket|防水圈|密封圈)", name))
        is_silicone_nbr = bool(re.search(r"(?:lsr|silicone|silicon|nbr|fluorosilicone|liquid\s*silicone)", mat))
        if sn in ("2-29", "2-30", "2-31", "2-32"):
            if is_oring:
                return True, 3, 3, ["零件符合 O-ring/密封件", "壓縮變形/耐化學/溢料/扭曲風險"]
            if is_silicone_nbr:
                return True, 1, 1, ["一般矽膠/彈性體成型參考檢核（非密封 O-ring）"]
            return False, 0, 0, []
        # Rev T P0 Plastic/Rubber entries (2-33..2-34)
        if sn == "2-33":
            if re.search(r"\bpcr\b", mat) and re.search(r"(?:\bpc\b|\babs\b|pc\s*[+/]\s*abs)", mat):
                return True, 3, 3, ["PCR PC/ABS 回收料分子鏈劣化/批次變異/ESC 風險"]
            if re.search(r"(?:\bpcr\b|回收|再生)", mat):
                return True, 2, 2, ["含 PCR/回收料之老化與耐環境應力開裂檢核"]
            return False, 0, 0, []
        if sn == "2-34":
            if re.search(r"(?:eartip|ear\s*tip|earfin|ear\s*pad|earpad|cushion|headband|耳塞|耳帽|耳墊|頭墊)", name) and is_silicone_nbr:
                return True, 3, 3, ["親膚矽膠耳塞/耳墊生物相容性 (ISO 10993-10/-23)"]
            if is_silicone_nbr and part.get("cosmetic_part") == "Y":
                return True, 2, 2, ["外觀親膚矽膠生物相容性評估 (ISO 10993-10/-23)"]
            return False, 0, 0, []

        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (3) 皮革編織品
    # ------------------------------------------------------------------
    if cat == "皮革編織品":
        is_light = _is_light_color(color, mat)
        is_dark = _is_dark_color(color, mat)
        is_mesh_fabric = bool(re.search(r"(?:mesh|fabric|cloth|woven|knit|saati|網布|网布|編織|織物)", blob))
        is_pu_leather = bool(re.search(r"(?:pleather|leather|protein|ear\s*pad|earpad|headband\s*pad|皮)", blob) or (re.search(r"\bpu\b", mat) and not "漆" in fin))

        if sn in ("3-1", "3-2", "3-3"):
            reasons.append("類別符合皮革/編織網布件")
            if sn == "3-3" and re.search(r"(?:背膠|(?<![\d.])3m\b|\btesa\b|\bpsa\b|雙面膠|膠貼|貼背膠)", blob):
                reasons.append("含背膠貼合（應力回彈與剝離失效）")
                return True, 2, 2, reasons
            return True, 1, 1, reasons
        if sn == "3-4":
            if is_dark:
                return True, 2, 2, ["深色布料/皮革摩擦與汗漬脫色風險"]
            return False, 0, 0, []
        if sn == "3-5":
            if is_light:
                return True, 2, 2, ["淺色布料/網布酚黃變風險"]
            return False, 0, 0, []
        if sn == "3-6":
            if is_pu_leather:
                return True, 2, 2, ["皮革/PU皮水解風險"]
            return False, 0, 0, []
        if sn == "3-7":
            if is_mesh_fabric:
                return True, 2, 2, ["編織布/網布起毛球與勾絲風險"]
            return False, 0, 0, []
        if sn == "3-8":
            if is_pu_leather:
                return True, 3, 2, ["PU/蛋白皮水解叢林測試 (ISO 1419 Method C)"]
            return False, 0, 0, []
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (4) 包裝
    # ------------------------------------------------------------------
    if cat == "包裝":
        if sn in ("4-1", "4-2"):
            return True, 2, 2, ["包裝材受潮抗壓/掉粉風險"]
        if sn == "4-3":
            if re.search(r"(?:box|彩盒|gift|sleeve|印刷)", blob):
                return True, 2, 2, ["彩盒/印刷包材耐磨與蹭色風險"]
            return True, 1, 1, ["包材表面摩擦風險"]
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (5) 線材接頭
    # ------------------------------------------------------------------
    if cat == "線材接頭":
        is_cable = bool(re.search(r"(?:cable|wire\b|cord\b|線材|傳輸線|充電線)", blob))
        is_conn = bool(re.search(r"(?:connector|usb|type-?c|jack|plug|receptacle|dongle|接頭|端子)", blob))
        if sn in ("5-1", "5-2", "5-3"):
            if is_cable:
                if sn == "5-3" and "usb" not in blob and "type-c" not in blob:
                    return True, 1, 1, ["線材高頻/焊接品質檢核"]
                return True, 2, 2, ["零件符合線材 (Cable)"]
            return False, 0, 0, []
        if sn == "5-4":
            if is_cable and "tpu" in blob:
                return True, 3, 2, ["線材明確採用 TPU 材質 (黃變/水解風險)"]
            if is_cable:
                return True, 1, 1, ["線材外被材質 (若含 TPU 須驗證抗黃變/水解)"]
            return False, 0, 0, []
        if sn in ("5-5", "5-6"):
            if is_conn or is_cable:
                return True, 2, 2, ["線材/連接器端子腐蝕與 SR 破裂風險"]
            return False, 0, 0, []
        if sn == "5-7":
            if is_conn and _SILVER_PLATING_RE.search(f"{fin} {mat}"):
                return True, 3, 2, ["連接器鍍層含銀電化學遷移風險"]
            if is_conn:
                return True, 1, 1, ["連接器鍍層含銀風險確認"]
            return False, 0, 0, []
        if sn == "5-8":
            if is_conn and re.search(r"(?:brass|黃銅|黄铜|\bcu\b)", mat):
                return True, 2, 2, ["連接器黃銅端子插拔力與保持力"]
            if is_conn:
                return True, 1, 1, ["連接器插拔力檢核"]
            return False, 0, 0, []
        if sn == "5-9":
            is_dongle_hw = "dongle" in blob and not _NON_CONN_GUARD_RE.search(name)
            if is_dongle_hw or (is_conn and re.search(r"(?:鐵|鉄|\bfe\b|steel|copper|銅)", mat)):
                return True, 2, 2, ["Dongle/鐵銅金屬外殼鹽霧腐蝕風險"]
            return False, 0, 0, []
        if sn == "5-10":
            if re.search(r"(?:usb[\s-]*c|type[\s-]*c|charg.*port|充電口)", blob):
                return True, 3, 2, ["EU 2022/2380 USB-C / USB PD 強制合規"]
            return False, 0, 0, []
        if sn == "5-11":
            if re.search(r"(?:usb[\s-]*c|type[\s-]*c|pogo|charg.*(?:pin|port|contact)|充電)", blob):
                return True, 3, 2, ["帶電汗液電解腐蝕與枝晶微短路 (ECM) 風險"]
            return False, 0, 0, []
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (6) PCB.FPC
    # ------------------------------------------------------------------
    if cat == "PCB.FPC":
        is_bat = bool(re.search(r"(?:battery|batt\b|coin\s*cell|pouch\s*cell|電池|电池)", blob))
        is_pcb = bool(re.search(r"(?:\bpcb\b|\bpcba\b|mainboard|主板)", blob))
        is_fpc = bool(re.search(r"(?:\bfpc\b|flex|軟板|軟排)", blob))
        if sn in ("6-1", "6-2", "6-3"):
            if is_bat:
                return True, 2, 2, ["零件符合電池 (Battery)"]
            return False, 0, 0, []
        if sn in ("6-4", "6-5"):
            if is_bat and ("coin" in blob or "扣式" in blob or "鈕扣" in blob):
                return True, 2, 2, ["零件符合扣式電池 (Coin Cell)"]
            if is_bat and "pouch" not in blob:
                return True, 1, 1, ["電池外觀尺寸/荷電保持確認"]
            return False, 0, 0, []
        if sn == "6-6":
            if is_bat and ("pouch" in blob or "軟包" in blob or "coin" not in blob):
                return True, 2, 2, ["電池循環壽命 (Cycle life) 檢核"]
            return False, 0, 0, []
        if sn in ("6-7", "6-8", "6-9"):
            if is_pcb:
                return True, 2, 2, ["零件符合 PCB 板階可靠度檢核"]
            return False, 0, 0, []
        if sn == "6-10":
            if is_pcb or is_fpc:
                return True, 2, 2, ["PCB/FPC 彎折斷裂檢核"]
            return False, 0, 0, []
        if sn in ("6-11", "6-12", "6-13"):
            if is_fpc:
                return True, 2, 2, ["零件符合 FPC 軟板動態彎折/覆蓋膜/補強板檢核"]
            return False, 0, 0, []
        if sn in ("6-14", "6-15"):
            if is_bat:
                tag = "EU 2023/1542 電池可拆換合規 (2027)" if sn == "6-14" else "IEC 62133-2 / IEC 62368-1 電池膨脹與熱失控防護"
                return True, 3, 2, [tag]
            return False, 0, 0, []
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (7) Switch
    # ------------------------------------------------------------------
    if cat == "Switch":
        if sn in ("7-1", "7-2"):
            return True, 2, 2, ["零件符合開關 (Switch) 回收料/潤滑脂檢核"]
        if sn == "7-3":
            if re.search(r"(?:slide|toggle|側撥|撥動)", blob):
                return True, 3, 2, ["零件符合側撥/撥動開關"]
            return True, 1, 1, ["開關內部彈簧固定結構確認"]
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (8) EE
    # ------------------------------------------------------------------
    if cat == "EE":
        if sn == "8-1" and re.search(r"(?:mini\s*led|ltst)", blob):
            return True, 2, 2, ["零件符合 MINI LED"]
        if sn == "8-2" and re.search(r"(?:ir\s*sensor|jsa-1225|紅外)", blob):
            return True, 2, 2, ["零件符合 IR Sensor"]
        if sn == "8-3" and re.search(r"(?:rf\s*switch|rtc6603)", blob):
            return True, 2, 2, ["零件符合 RF Switch"]
        if sn == "8-4" and re.search(r"(?:降噪|anc\s*ic|as3435)", blob):
            return True, 2, 2, ["零件符合降噪 IC"]
        if sn == "8-5" and re.search(r"(?:\bmcu\b|touch\s*ic|cy8c)", blob):
            return True, 2, 2, ["零件符合 MCU / Touch IC"]
        if sn == "8-6" and re.search(r"(?:bluetooth|藍芽|藍牙|bluenrg)", blob):
            return True, 2, 2, ["零件符合 Bluetooth IC"]
        if sn == "8-7" and re.search(r"(?:\bled\b|full\s*color\s*led)", blob):
            return True, 2, 2, ["零件符合 LED (MSL/ESD 管控)"]
        if sn == "8-8" and re.search(r"(?:\bptc\b|自恢復保險絲)", blob):
            return True, 2, 2, ["零件符合 PTC"]
        if sn == "8-9" and re.search(r"(?:varistor|壓敏電阻)", blob):
            return True, 2, 2, ["零件符合 Varistor"]
        if sn == "8-10" and re.search(r"(?:\bmlcc\b|陶瓷電容)", blob):
            return True, 2, 2, ["零件符合 MLCC"]
        if sn == "8-11" and re.search(r"(?:\bdiode\b|二極體|二極管)", blob):
            return True, 2, 2, ["零件符合 Diode"]
        if sn == "8-12":
            return True, 2, 2, ["EE ESD 敏感元件 HBM 耐壓等級選型檢核"]
        return False, 0, 0, []

    # ------------------------------------------------------------------
    # (9) 輔材/膠黏劑
    # ------------------------------------------------------------------
    if cat == "輔材/膠黏劑":
        if sn == "9-1":
            if re.search(r"(?:silicone|silicon|矽膠|硅胶|lsr)", blob):
                return True, 3, 2, ["矽膠系輔材/膠黏劑矽氧烷 (D4/D5/D6) 逸氣毒化接點與 SVHC 風險"]
            return False, 0, 0, []
        return False, 0, 0, []

    return False, 0, 0, []


def _join_test_plan(
    bom_parts: list[dict[str, Any]],
    test_plan_data: dict[str, Any] | None,
) -> tuple[str, str, int, int, list[str], dict[int, tuple[str, list[str]]]]:
    """Join BOM parts to Rel. Test Plan and resolve Two-Tier Test Coverage.

    Returns:
      (coverage_mode, coverage_note, join_matched, join_unlisted, project_planned_tests,
       part_idx -> (test_plan_status, planned_tests))
    """
    if test_plan_data is None:
        return (
            "no_test_plan",
            "未匯入 Rel. Test Plan，僅執行 BOM 物料風險比對。",
            0,
            0,
            [],
            {idx: ("no_test_plan", []) for idx in range(len(bom_parts))},
        )
    if test_plan_data.get("kind") != "test_plan":
        raise ValueError(
            f"test_plan_data 類型錯誤：預期 'test_plan'，實際為 {test_plan_data.get('kind')!r}。"
        )

    tp_parts = test_plan_data.get("parts", [])
    proj_tests = list(test_plan_data.get("project_planned_tests", []))
    has_per_part = bool(test_plan_data.get("has_per_part_marks"))

    if has_per_part:
        coverage_mode = "per_part"
        coverage_note = "依 Rel. Test Plan 單顆料件矩陣勾選狀態進行逐項測試覆蓋比對。"
    elif proj_tests:
        coverage_mode = "project_fallback"
        coverage_note = "矩陣無單顆勾選，依測試項目列表比對（Build X / MP 專案級測項）。"
    else:
        coverage_mode = "per_part"
        coverage_note = "Rel. Test Plan 矩陣與測試項目列表均無已勾選測項，列出所有建議測試缺口。"

    # Build indices on Test Plan parts
    by_pn: dict[str, list[dict[str, Any]]] = defaultdict(list)
    by_drw_name: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    by_name: dict[str, list[dict[str, Any]]] = defaultdict(list)

    for tp in tp_parts:
        for pn in tp.get("normalized_pns", []):
            by_pn[pn].append(tp)
        drw_k = _norm(tp.get("drawing_no", ""))
        name_k = _norm(tp.get("part_name", ""))
        if drw_k and name_k:
            by_drw_name[(drw_k, name_k)].append(tp)
        if name_k:
            by_name[name_k].append(tp)

    join_matched = 0
    join_unlisted = 0
    part_mapping: dict[int, tuple[str, list[str]]] = {}

    for idx, bp in enumerate(bom_parts):
        matched_tps: list[dict[str, Any]] = []
        for pn in bp.get("normalized_pns", []):
            if pn in by_pn:
                matched_tps.extend(by_pn[pn])
        if not matched_tps:
            drw_k = _norm(bp.get("drawing_no", ""))
            name_k = _norm(bp.get("part_name", ""))
            if drw_k and name_k and (drw_k, name_k) in by_drw_name:
                matched_tps.extend(by_drw_name[(drw_k, name_k)])
            elif name_k and name_k in by_name:
                matched_tps.extend(by_name[name_k])

        if matched_tps:
            join_matched += 1
            if has_per_part:
                merged_tests: list[str] = []
                seen_t: set[str] = set()
                for tp in matched_tps:
                    for t in tp.get("planned_tests", []):
                        if t not in seen_t:
                            seen_t.add(t)
                            merged_tests.append(t)
                part_mapping[idx] = ("matched", merged_tests)
            else:
                part_mapping[idx] = ("project_fallback", proj_tests)
        else:
            if proj_tests and not has_per_part:
                join_matched += 1
                part_mapping[idx] = ("project_fallback", proj_tests)
            else:
                join_unlisted += 1
                part_mapping[idx] = ("未列於 Test Plan", [])

    return coverage_mode, coverage_note, join_matched, join_unlisted, proj_tests, part_mapping


def _dedupe_parts(parts: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Deduplicate identical parts across color sheets while preserving stronger flags, image, and test marks."""
    deduped: list[dict[str, Any]] = []
    by_key: dict[tuple[Any, ...], dict[str, Any]] = {}
    for p in parts:
        pns = tuple(p.get("normalized_pns") or [])
        if pns:
            key = (
                pns,
                _norm(p.get("part_name", "")),
                _norm(p.get("material_spec", "")),
                _norm(p.get("finish_process", "")),
                _norm(p.get("color", "")),
            )
        else:
            key = (
                _norm(p.get("drawing_no", "")),
                _norm(p.get("part_name", "")),
                _norm(p.get("part_type", "")),
                _norm(p.get("material_spec", "")),
                _norm(p.get("finish_process", "")),
                _norm(p.get("color", "")),
                _norm(p.get("source_variant", "")),
            )
        existing = by_key.get(key)
        if existing is None:
            copy_p = dict(p)
            if "planned_tests" in copy_p and isinstance(copy_p["planned_tests"], list):
                copy_p["planned_tests"] = list(copy_p["planned_tests"])
            by_key[key] = copy_p
            deduped.append(copy_p)
        else:
            if not existing.get("has_image") and p.get("has_image"):
                existing["has_image"] = True
                existing["sheet"] = p.get("sheet", existing.get("sheet"))
                existing["row"] = p.get("row", existing.get("row"))
            if existing.get("cosmetic_part") != "Y" and p.get("cosmetic_part") == "Y":
                existing["cosmetic_part"] = "Y"
            if existing.get("new_part") != "Y" and p.get("new_part") == "Y":
                existing["new_part"] = "Y"
            extra_tests = p.get("planned_tests") or []
            if extra_tests:
                merged = list(existing.get("planned_tests") or [])
                seen_t = set(merged)
                for t in extra_tests:
                    if t not in seen_t:
                        seen_t.add(t)
                        merged.append(t)
                existing["planned_tests"] = merged
    return deduped


def analyze_project(
    checklist_items: list[dict[str, Any]],
    bom_path: str | Path | None = None,
    test_plan_path: str | Path | None = None,
    bom_data: dict[str, Any] | None = None,
    test_plan_data: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Match BOM / Rel. Test Plan parts against 107 Checklist items & detect test gaps."""
    if bom_data is None and bom_path is not None:
        bom_data = parse_workbook(bom_path)
    if test_plan_data is None and test_plan_path is not None:
        test_plan_data = parse_workbook(test_plan_path)

    if bom_data is None and test_plan_data is None:
        raise ValueError("請至少提供一份 ME BOM 或 Rel. Test Plan 工作簿進行分析。")

    # Allow passing a Test Plan alone as bom_path or test_plan_path without mislabeling bom_file
    is_tp_only = False
    if bom_data is not None and bom_data.get("kind") == "test_plan" and test_plan_data is None:
        test_plan_data = bom_data
        bom_data = None
        is_tp_only = True
    elif bom_data is None and test_plan_data is not None:
        is_tp_only = True

    source_data = test_plan_data if is_tp_only else bom_data
    raw_parts = list(source_data.get("parts", [])) if source_data else []
    parts = _dedupe_parts(raw_parts)

    coverage_mode, coverage_note, join_matched, join_unlisted, proj_tests, part_tp_map = _join_test_plan(
        parts, test_plan_data
    )

    part_cats_list = [_detect_part_categories(p) for p in parts]

    risks: list[dict[str, Any]] = []
    for item in checklist_items:
        matched_parts: list[dict[str, Any]] = []
        agg_covered: list[str] = []
        agg_missing: list[str] = []
        seen_cov: set[str] = set()
        seen_mis: set[str] = set()
        any_high = False

        for idx, part in enumerate(parts):
            ok, score, dims, reasons = _match_part_to_item(part, part_cats_list[idx], item)
            if not ok:
                continue

            tp_status, planned_tests = part_tp_map[idx]
            if coverage_mode == "no_test_plan":
                cov, mis = [], []
            else:
                cov, mis = _evaluate_test_coverage(item.get("suggested_tests", ""), planned_tests)

            is_new_part = part.get("new_part") == "Y"
            base_sev = str(item.get("default_severity") or "Medium").strip()
            if base_sev not in ("High", "Medium", "Info"):
                base_sev = "Medium"
            # Respect SSOT default_severity as baseline; only escalate to High on test gaps or explicit new_part
            if bool(mis) or is_new_part:
                part_risk = "High"
                any_high = True
            elif coverage_mode != "no_test_plan" and (dims >= 2 or score >= 2) and base_sev == "High":
                part_risk = "High"
                any_high = True
            else:
                part_risk = base_sev
                if part_risk == "High":
                    any_high = True

            for t in cov:
                if t not in seen_cov:
                    seen_cov.add(t)
                    agg_covered.append(t)
            for t in mis:
                if t not in seen_mis:
                    seen_mis.add(t)
                    agg_missing.append(t)

            part_key = f"{part.get('sheet', '')}::{part.get('row', 0)}"
            matched_parts.append(
                {
                    "part_key": part_key,
                    "sheet": part.get("sheet", ""),
                    "row": part.get("row", 0),
                    "part_number": part.get("part_number", ""),
                    "drawing_no": part.get("drawing_no", ""),
                    "part_name": part.get("part_name", ""),
                    "part_type": part.get("part_type", ""),
                    "material_spec": part.get("material_spec", ""),
                    "finish_process": part.get("finish_process", ""),
                    "color": part.get("color", ""),
                    "cosmetic_part": part.get("cosmetic_part", ""),
                    "new_part": part.get("new_part", ""),
                    "source_variant": part.get("source_variant", ""),
                    "has_image": bool(part.get("has_image")),
                    "match_reasons": reasons,
                    "match_score": score,
                    "part_risk_level": part_risk,
                    "test_plan_status": tp_status,
                    "planned_tests": planned_tests,
                    "covered_tests": cov,
                    "missing_tests": mis,
                }
            )

        if not matched_parts:
            continue

        # Aggregate missing tests at Checklist item level: respect SSOT default_severity as baseline
        base_sev = str(item.get("default_severity") or "Medium").strip()
        if base_sev not in ("High", "Medium", "Info"):
            base_sev = "Medium"
        if bool(agg_missing) or any_high:
            item_risk_level = "High"
        else:
            item_risk_level = base_sev
        default_owners = list(item.get("default_owners") or [])
        if not default_owners:
            default_owners = {
                "包裝": ["PKG", "CE"],
                "PCB.FPC": ["EE", "ME"],
                "EE": ["EE"],
                "Switch": ["EE", "ME"],
                "皮革編織品": ["CMF", "ME"],
                "線材接頭": ["ME", "EE"],
                "塑膠橡膠": ["ME", "CMF"],
                "金屬": ["ME", "SQE"],
                "輔材/膠黏劑": ["ME", "SQE", "EE"],
            }.get(item["category_name"], ["ME"])

        risks.append(
            {
                "sn": item["sn"],
                "category_name": item["category_name"],
                "risk_level": item_risk_level,
                "default_severity": item.get("default_severity", item_risk_level),
                "owner_roles": default_owners,
                "highlighted": item_risk_level == "High" or bool(agg_missing),
                "excluded_part_keys": [],
                "part_scenario": item.get("part_scenario", ""),
                "material_detail": item.get("material_detail", ""),
                "process_finish": item.get("process_finish", ""),
                "check_point": item.get("check_point", ""),
                "failure_risk": item.get("failure_risk", ""),
                "lesson_learn": item.get("lesson_learn", ""),
                "suggested_tests": item.get("suggested_tests", ""),
                "industrial_standards": item.get("industrial_standards", ""),
                "design_criteria": item.get("design_criteria", ""),
                "reference_models": item.get("reference_models", ""),
                "review_status": item.get("review_status", ""),
                "is_pending_ce": bool(item.get("is_pending_ce")),
                "images": list(item.get("images", [])),
                "matched_parts": matched_parts,
                "covered_tests": agg_covered,
                "missing_tests": agg_missing,
                "coverage_mode": coverage_mode,
                "ce_action_note": item.get("action", ""),
            }
        )

    # Sort High -> Medium -> Info, then by missing test count desc
    _sev_rank = {"High": 0, "Medium": 1, "Info": 2}
    risks.sort(key=lambda r: (_sev_rank.get(r["risk_level"], 1), -len(r["missing_tests"])))

    high_cnt = sum(1 for r in risks if r["risk_level"] == "High")
    med_cnt = sum(1 for r in risks if r["risk_level"] == "Medium")
    info_cnt = sum(1 for r in risks if r["risk_level"] == "Info")
    pending_cnt = sum(1 for r in risks if r["is_pending_ce"])
    gap_cnt = sum(1 for r in risks if r["missing_tests"])

    bom_file = bom_data.get("file_name", "") if bom_data else ""
    tp_file = test_plan_data.get("file_name", "") if test_plan_data else ""
    excluded_cancelled = list(bom_data.get("excluded_cancelled_rows") or []) if bom_data else []

    summary = {
        "bom_file": bom_file,
        "test_plan_file": tp_file,
        "bom_sheets": list(bom_data.get("sheets_parsed", [])) if bom_data else [],
        "test_plan_sheets": list(test_plan_data.get("sheets_parsed", [])) if test_plan_data else [],
        "total_parts": len(raw_parts),
        "unique_parts_evaluated": len(parts),
        "excluded_cancelled_count": len(excluded_cancelled),
        "excluded_cancelled_rows": excluded_cancelled,
        "matched_checklist_count": len(risks),
        "high_risk_count": high_cnt,
        "medium_risk_count": med_cnt,
        "info_risk_count": info_cnt,
        "pending_ce_risk_count": pending_cnt,
        "test_gap_count": gap_cnt,
        "coverage_mode": coverage_mode,
        "coverage_note": coverage_note,
        "join_matched_parts": join_matched,
        "join_unlisted_parts": join_unlisted,
        "project_planned_tests": proj_tests,
    }
    return {"project_summary": summary, "risks": risks}
