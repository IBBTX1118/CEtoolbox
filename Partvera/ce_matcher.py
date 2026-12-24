# Filename: ce_matcher.py
# Description: CE Toolbox v3.17.0 — 統一多階層測項匹配引擎，封裝樣板索引建立與 5 階比對演算法。
# Version: 3.17.0

import re
import difflib
import logging
from ce_config import clean_str, extract_chinese, extract_english_keywords


class TestItemMatcher:
    """多階層測項比對引擎"""

    def __init__(self):
        self.code_to_row = {}
        self.cn_to_row = {}
        self.en_to_row = {}
        self.clean_to_row = {}
        self.all_valid_rows = set()
        self.last_match_info = {}
        self._match_cache = {}

    def build_index_from_template(self, b_vals: list, c_vals: list, d_vals: list, max_r: int = None) -> None:
        """根據樣板的 B 欄 (代碼)、C 欄 (測項名稱) 與 D 欄建立多維索引"""
        self.code_to_row.clear()
        self.cn_to_row.clear()
        self.en_to_row.clear()
        self.clean_to_row.clear()
        self.all_valid_rows.clear()
        self.last_match_info.clear()
        self._match_cache.clear()

        limit = max_r if max_r is not None else max(len(b_vals or []), len(c_vals or []), len(d_vals or []))

        for r_idx in range(limit):
            row_num = r_idx + 1
            b_val = b_vals[r_idx] if b_vals and r_idx < len(b_vals) else None
            c_val = c_vals[r_idx] if c_vals and r_idx < len(c_vals) else None
            d_val = d_vals[r_idx] if d_vals and r_idx < len(d_vals) else None

            if not b_val and not c_val and not d_val:
                continue

            # 略過 Header
            b_str = str(b_val).strip() if b_val else ""
            c_str = str(c_val).strip() if c_val else ""
            if b_str in ["測試碼ID", "ID"] or c_str in ["測項 Test item", "Test Item"]:
                continue

            self.all_valid_rows.add(row_num)

            # 1. 測試碼索引
            if b_val:
                b_clean = clean_str(b_val)
                if b_clean and b_clean not in self.code_to_row:
                    self.code_to_row[b_clean] = row_num

            # 2. 中文與英文關鍵字索引
            if c_val:
                cn_full = extract_chinese(c_val)
                if cn_full and len(cn_full) >= 2 and cn_full not in self.cn_to_row:
                    self.cn_to_row[cn_full] = row_num

                for line in re.split(r'[\n\r]+', str(c_val)):
                    cn_line = extract_chinese(line.strip())
                    if cn_line and len(cn_line) >= 2 and cn_line not in self.cn_to_row:
                        self.cn_to_row[cn_line] = row_num

                for en_kw in extract_english_keywords(c_val):
                    en_kw_clean = clean_str(en_kw)
                    if en_kw_clean and len(en_kw_clean) >= 2 and en_kw_clean not in self.en_to_row:
                        self.en_to_row[en_kw_clean] = row_num

            # 3. 完整 Clean 文字索引
            for val in [b_val, c_val, d_val]:
                if val:
                    cs = clean_str(val)
                    if cs and len(cs) > 1 and cs not in self.clean_to_row:
                        self.clean_to_row[cs] = row_num

    def match_item(self, test_str: str, id_str: str = "") -> int | None:
        """使用多階演算法比對輸入測項，回傳命中的樣板列號 (1-indexed)，若無匹配回傳 None"""
        cache_key = (test_str, id_str)
        if cache_key in self._match_cache:
            matched_row, cached_info = self._match_cache[cache_key]
            self.last_match_info = dict(cached_info)
            return matched_row
        matched_row = self._match_item_uncached(test_str, id_str)
        self._match_cache[cache_key] = (matched_row, dict(self.last_match_info))
        return matched_row

    def _match_item_uncached(self, test_str: str, id_str: str = "") -> int | None:
        self.last_match_info = {}

        # 第一階：ID 代碼精確比對
        if id_str:
            c_id = clean_str(id_str)
            if c_id in self.code_to_row:
                matched_row = self.code_to_row[c_id]
                self.last_match_info = {"type": "ID", "key": c_id}
                return matched_row

        if not test_str:
            return None

        # 第二階：測試碼/中文精確比對
        t_clean = clean_str(test_str)
        if t_clean in self.code_to_row:
            matched_row = self.code_to_row[t_clean]
            self.last_match_info = {"type": "CODE_EXACT", "key": t_clean}
            return matched_row

        c_cn = extract_chinese(test_str)
        if c_cn and c_cn in self.cn_to_row:
            matched_row = self.cn_to_row[c_cn]
            self.last_match_info = {"type": "CN_EXACT", "key": c_cn}
            return matched_row

        # 第三階：中文子字串包含比對 (確保「冷熱衝擊測試」可對應「冷熱衝擊」等包含關係)
        if c_cn:
            best_match_len = 0
            best_match_row = None
            best_match_key = None
            for cn_key, row_num in self.cn_to_row.items():
                if c_cn in cn_key or cn_key in c_cn:
                    match_len = min(len(c_cn), len(cn_key))
                    if match_len > best_match_len and match_len >= 2:
                        best_match_len = match_len
                        best_match_row = row_num
                        best_match_key = cn_key
            if best_match_row is not None:
                self.last_match_info = {"type": "CN_SUBSTRING", "key": best_match_key, "match_len": best_match_len}
                return best_match_row

        # 第四階：英文關鍵字比對 (直接比對與 difflib 模糊比對)
        val_en = re.sub(r'[^a-zA-Z0-9 ]', ' ', str(test_str))
        val_en_clean = clean_str(' '.join(val_en.split()).lower())
        if val_en_clean in self.en_to_row:
            matched_row = self.en_to_row[val_en_clean]
            self.last_match_info = {"type": "EN_EXACT", "key": val_en_clean}
            return matched_row
        elif t_clean in self.en_to_row:
            matched_row = self.en_to_row[t_clean]
            self.last_match_info = {"type": "EN_EXACT", "key": t_clean}
            return matched_row

        en_target = val_en_clean if len(val_en_clean) > 4 else t_clean
        if len(en_target) > 4:
            best_match = None
            best_ratio = 0.0
            best_key = None
            for en_kw, r_val in self.en_to_row.items():
                ratio = difflib.SequenceMatcher(None, en_target, en_kw).ratio()
                if ratio > best_ratio:
                    best_ratio = ratio
                    best_match = r_val
                    best_key = en_kw
            if best_ratio >= 0.8:
                self.last_match_info = {"type": "EN_FUZZY", "key": best_key, "ratio": best_ratio}
                return best_match

        # 第五階：中文模糊比對 (difflib)
        if c_cn and len(c_cn) >= 3:
            best_match = None
            best_ratio = 0.0
            best_key = None
            for t_cn, r_idx_val in self.cn_to_row.items():
                if len(t_cn) >= 3:
                    ratio = difflib.SequenceMatcher(None, c_cn, t_cn).ratio()
                    if ratio > best_ratio:
                        best_ratio = ratio
                        best_match = r_idx_val
                        best_key = t_cn
            if best_ratio >= 0.8:
                self.last_match_info = {"type": "CN_FUZZY", "key": best_key, "ratio": best_ratio}
                return best_match

        # 第六階：全文字串清除比對
        if t_clean in self.clean_to_row:
            matched_row = self.clean_to_row[t_clean]
            self.last_match_info = {"type": "CLEAN_EXACT", "key": t_clean}
            return matched_row

        return None
