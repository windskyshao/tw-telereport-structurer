"""
電傳謄本輸出模組
==================

功能：
- TXT 格式輸出（純文字，易讀）
- Excel 格式輸出（表格，易分析）
- 符合電子謄本結構化程式的格式標準

建立日期：2025-11-16
版本：見 telereport_simple.__version__（產品版本單一來源）
"""

import os
import json
from typing import Dict, List, Any
from datetime import datetime
import pandas as pd


# ============================================================
# 🔥 main.py 物件編輯相容輸出（trans_*.json）
# ------------------------------------------------------------
# 電傳 merger 會把「土地標示部/土地所有權部/建物標示部…」合併成單一 dict；
# 但 main.py 的 convert_transcript_to_final_data 期望的是「謄本記錄陣列」，
# 每筆 {謄本類型, 基本資訊, 標示部, 所有權部, 他項權利部}，土地/建物各一筆、
# 分部 key 不帶前綴（靠「謄本類型」區分）。這裡把 merger 的合併「逆轉」回陣列。
# ============================================================
def _flatten_building_title(title: Dict) -> Dict:
    """把建物標示部裡的巢狀 list（層次/附屬建物/共有部分/停車位）攤平成
    main.py 期望的索引 key（層次/層次面積/層次1/…）。第一筆無後綴，第二筆起加 1、2…。"""
    if not isinstance(title, dict):
        return title or {}
    out = dict(title)

    def _sfx(idx):
        return "" if idx == 0 else str(idx)

    # 層次列表 [{層次, 面積}] → 層次{i} / 層次面積{i}
    floors = out.pop("層次", None)
    if isinstance(floors, list):
        for idx, fl in enumerate(floors):
            s = _sfx(idx)
            out["層次" + s] = (fl.get("層次", "") or "").strip()
            out["層次面積" + s] = fl.get("面積", "")
    # 附屬建物列表 [{用途, 面積}] → 附屬建物用途{i} / 附屬建物面積{i}
    accs = out.pop("附屬建物", None)
    if isinstance(accs, list):
        for idx, ac in enumerate(accs):
            s = _sfx(idx)
            out["附屬建物用途" + s] = (ac.get("用途", "") or "").strip()
            out["附屬建物面積" + s] = ac.get("面積", "")
    # 共有部分列表 [{建號, 面積, 權利範圍}] → 共有部分建號{i} / 共有部分面積{i} / 權利範圍{i}
    commons = out.pop("共有部分", None)
    if isinstance(commons, list):
        for idx, cm in enumerate(commons):
            s = _sfx(idx)
            out["共有部分建號" + s] = cm.get("建號", "")
            out["共有部分面積" + s] = cm.get("面積", "")
            out["權利範圍" + s] = cm.get("權利範圍", "")
    # 停車位列表 [{編號, 權利範圍}] → 含停車位編號{i}
    parks = out.pop("停車位", None)
    if isinstance(parks, list):
        for idx, pk in enumerate(parks):
            s = _sfx(idx)
            out["含停車位編號" + s] = pk.get("編號", "")
    return out


def to_transcript_records(merged: Dict) -> List[Dict]:
    """電傳合併 dict → 與電子謄本 / main.py 物件編輯相容的謄本記錄陣列。"""
    base = merged.get("基本資訊", {}) or {}
    records: List[Dict] = []

    def _align_owners(owners):
        # 對齊欄位名：所有權人統一編號 → 統一編號（與 pdf_parser 一致）
        out = []
        for o in (owners or []):
            o2 = dict(o)
            if "統一編號" not in o2 and "所有權人統一編號" in o2:
                o2["統一編號"] = o2["所有權人統一編號"]
            out.append(o2)
        return out

    # 土地謄本記錄
    if merged.get("土地標示部") or merged.get("土地所有權部") or merged.get("土地他項權利部"):
        records.append({
            "謄本類型": "土地謄本 - 電傳",
            "基本資訊": dict(base),
            "標示部": merged.get("土地標示部", {}) or {},
            "所有權部": _align_owners(merged.get("土地所有權部", [])),
            "他項權利部": merged.get("土地他項權利部", []) or [],
        })

    # 建物謄本記錄
    if merged.get("建物標示部") or merged.get("建物所有權部") or merged.get("建物他項權利部"):
        records.append({
            "謄本類型": "建物謄本 - 電傳",
            "基本資訊": dict(base),
            "標示部": _flatten_building_title(merged.get("建物標示部", {}) or {}),
            "所有權部": _align_owners(merged.get("建物所有權部", [])),
            "他項權利部": merged.get("建物他項權利部", []) or [],
        })

    return records


def write_transcript_json(merged: Dict, output_path: str) -> str:
    """把電傳合併資料轉成 main.py 物件編輯相容格式，寫成 trans_*.json。回傳路徑。"""
    records = to_transcript_records(merged)
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)
    return output_path


def _reorder_dynamic_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    通用的 DataFrame 欄位排序：
    確保帶有編號後綴的動態欄位（如 層次1, 層次2, 附屬建物用途1 等）
    按「同組欄位聚集、編號遞增」的順序排列，而非被 pandas 散落到最後。

    排序邏輯：
    1. 辨識帶數字後綴的欄位（如 "層次1", "層次面積2"）並按組分群
    2. 固定欄位（無數字後綴）保持原始順序
    3. 相鄰且首編號相同的前綴組（如 "層次" 和 "層次面積"）視為「兄弟組」，
       按編號交錯排列：層次1, 層次面積1, 層次2, 層次面積2, ...
    4. 單獨的動態欄位組在其「首次出現位置」插入，組內按編號排序
    """
    import re as _re

    if df.empty:
        return df

    all_cols = list(df.columns)

    # 將欄位分為：固定欄位 vs 動態欄位（帶數字後綴）
    dynamic_pattern = _re.compile(r'^(.+?)(\d+)$')
    fixed_cols = []           # [(原始索引, 欄位名)]
    dynamic_groups = {}       # {前綴: [(數字, 欄位名)]}
    group_first_index = {}    # {前綴: 最小原始索引}

    for idx, col in enumerate(all_cols):
        m = dynamic_pattern.match(col)
        if m:
            prefix = m.group(1)
            num = int(m.group(2))
            if prefix not in dynamic_groups:
                dynamic_groups[prefix] = []
                group_first_index[prefix] = idx
            dynamic_groups[prefix].append((num, col))
        else:
            fixed_cols.append((idx, col))

    if not dynamic_groups:
        return df

    for prefix in dynamic_groups:
        dynamic_groups[prefix].sort(key=lambda x: x[0])

    # 偵測「兄弟組」：首次出現索引連續 且 首編號相同的前綴組
    # 例如 "層次"(idx=17,首編號1) 和 "層次面積"(idx=18,首編號1) → 兄弟組
    sorted_prefixes = sorted(group_first_index.keys(),
                             key=lambda p: group_first_index[p])

    super_groups = []  # [ [prefix1, prefix2, ...], ... ]
    current_sg = [sorted_prefixes[0]]
    for i in range(1, len(sorted_prefixes)):
        prev_p = sorted_prefixes[i - 1]
        curr_p = sorted_prefixes[i]
        prev_idx = group_first_index[prev_p]
        curr_idx = group_first_index[curr_p]
        prev_first_num = dynamic_groups[prev_p][0][0]
        curr_first_num = dynamic_groups[curr_p][0][0]
        if curr_idx == prev_idx + 1 and prev_first_num == curr_first_num:
            current_sg.append(curr_p)
        else:
            super_groups.append(current_sg)
            current_sg = [curr_p]
    super_groups.append(current_sg)

    # 重組欄位順序
    inserted = set()
    ordered = []

    events = []
    for idx, col in fixed_cols:
        events.append((idx, 'fixed', col, None))
    for sg in super_groups:
        first_idx = group_first_index[sg[0]]
        events.append((first_idx, 'group', None, sg))
    events.sort(key=lambda x: x[0])

    for _, event_type, col, sg in events:
        if event_type == 'fixed':
            ordered.append(col)
        elif event_type == 'group':
            sg_key = tuple(sg)
            if sg_key in inserted:
                continue
            inserted.add(sg_key)
            if len(sg) == 1:
                # 單一前綴組：按編號排序輸出
                for _, col_name in dynamic_groups[sg[0]]:
                    ordered.append(col_name)
            else:
                # 兄弟組：按編號交錯排列
                all_nums = sorted({n for p in sg for n, _ in dynamic_groups[p]})
                # 建立快速查找表
                lookup = {}
                for p in sg:
                    for n, col_name in dynamic_groups[p]:
                        lookup[(p, n)] = col_name
                for num in all_nums:
                    for p in sg:
                        if (p, num) in lookup:
                            ordered.append(lookup[(p, num)])

    return df[ordered]


class TelereportOutputWriter:
    """電傳謄本輸出寫入器"""

    def __init__(self):
        self.timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    def write_txt(self, data: Dict, output_path: str) -> str:
        """
        輸出 TXT 格式

        Args:
            data: 謄本資料（JSON格式）
            output_path: 輸出檔案路徑

        Returns:
            輸出檔案的完整路徑
        """
        lines = []

        # 標題
        lines.append("=" * 60)
        lines.append(data.get("謄本類型", "土地謄本 - 電傳"))
        lines.append("=" * 60)
        lines.append("")

        # 基本資訊
        lines.append("【基本資訊】")
        basic_info = data.get("基本資訊", {})
        for key, value in basic_info.items():
            lines.append(f"{key}：{value}")
        lines.append("")

        # 土地標示部
        if data.get("土地標示部"):
            lines.append("=" * 60)
            lines.append("土地標示部")
            lines.append("=" * 60)
            self._write_section_to_txt(data["土地標示部"], lines)
            lines.append("")

        # 土地所有權部
        if data.get("土地所有權部"):
            lines.append("=" * 60)
            lines.append("土地所有權部")
            lines.append("=" * 60)
            for i, record in enumerate(data["土地所有權部"], 1):
                lines.append(f"【記錄 {record.get('記錄編號', str(i).zfill(4))}】")
                self._write_section_to_txt(record, lines, indent="")
                lines.append("")

        # 土地他項權利部
        if data.get("土地他項權利部"):
            lines.append("=" * 60)
            lines.append("土地他項權利部")
            lines.append("=" * 60)
            for i, record in enumerate(data["土地他項權利部"], 1):
                lines.append(f"【記錄 {i:04d}】")
                # 過濾掉在標示部已有的欄位（縣市、鄉鎮市區、地號、地段）
                filtered_record = {k: v for k, v in record.items()
                                  if k not in ["縣市", "鄉鎮市區", "地號", "地段"]}
                self._write_section_to_txt(filtered_record, lines, indent="")
                lines.append("")

        # 建物標示部
        if data.get("建物標示部") and data["建物標示部"]:
            lines.append("=" * 60)
            lines.append("建物標示部")
            lines.append("=" * 60)
            self._write_section_to_txt(data["建物標示部"], lines)
            lines.append("")

        # 建物所有權部
        if data.get("建物所有權部"):
            lines.append("=" * 60)
            lines.append("建物所有權部")
            lines.append("=" * 60)
            for i, record in enumerate(data["建物所有權部"], 1):
                lines.append(f"【記錄 {i:04d}】")
                self._write_section_to_txt(record, lines, indent="")
                lines.append("")

        # 建物他項權利部
        if data.get("建物他項權利部"):
            lines.append("=" * 60)
            lines.append("建物他項權利部")
            lines.append("=" * 60)
            for i, record in enumerate(data["建物他項權利部"], 1):
                lines.append(f"【記錄 {i:04d}】")
                self._write_section_to_txt(record, lines, indent="")
                lines.append("")

        # 處理資訊
        if data.get("處理資訊"):
            lines.append("=" * 60)
            lines.append("處理資訊")
            lines.append("=" * 60)
            self._write_section_to_txt(data["處理資訊"], lines)

        # 寫入檔案
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines))

        return output_path

    def _write_section_to_txt(self, section: Dict, lines: List[str], indent: str = ""):
        """將區段寫入 TXT"""
        for key, value in section.items():
            if isinstance(value, dict):
                # 群組欄位（如：前次移轉現值或原規定地價）
                lines.append(f"{indent}{key}：")
                for sub_key, sub_value in value.items():
                    lines.append(f"{indent}  {sub_key}：{sub_value}")
            elif isinstance(value, list):
                # 列表欄位
                if value:
                    # 檢查是否為結構化列表（元素是字典）
                    if value and isinstance(value[0], dict):
                        # 結構化列表（如：附屬建物、共有部分、停車位）
                        lines.append(f"{indent}{key}：")
                        for i, item in enumerate(value, 1):
                            lines.append(f"{indent}  [{i}]")
                            for sub_key, sub_value in item.items():
                                lines.append(f"{indent}    {sub_key}：{sub_value}")
                    else:
                        # 簡單列表
                        lines.append(f"{indent}{key}：{', '.join(str(v) for v in value)}")
                else:
                    lines.append(f"{indent}{key}：(無)")
            else:
                # 一般欄位
                # 處理多行文字
                if isinstance(value, str) and '\n' in value:
                    lines.append(f"{indent}{key}：")
                    for line in value.split('\n'):
                        if line.strip():
                            lines.append(f"{indent}             {line}")
                else:
                    lines.append(f"{indent}{key}：{value}")

    def write_excel(self, data: Dict, output_path: str, lot_number: int = 1) -> str:
        """
        輸出 Excel 格式（符合電子謄本格式）

        Args:
            data: 謄本資料（JSON格式）
            output_path: 輸出檔案路徑
            lot_number: 地號編號（用於編號欄位）

        Returns:
            輸出檔案的完整路徑
        """
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        # 基本資訊
        basic_info = data.get("基本資訊", {})
        source_files = data.get("處理資訊", {}).get("來源檔案", [])
        source_file_str = ", ".join(source_files) if source_files else ""
        transcript_type = data.get("謄本類型", "土地謄本 - 電傳")
        lot_id = basic_info.get("地號建號", "")

        # 創建 Excel writer
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            sheet_created = False  # 追蹤是否創建了至少一個工作表

            # 1. 土地標示部（只有當有實際資料時才創建）
            land_title = data.get("土地標示部", {})
            if land_title and len(land_title) > 0:
                df = self._create_land_title_sheet(
                    land_title,
                    lot_number,
                    source_file_str,
                    transcript_type,
                    lot_id,
                    basic_info
                )
                df.to_excel(writer, sheet_name='土地標示部', index=False)
                self._auto_adjust_column_width(writer.sheets['土地標示部'], df)
                sheet_created = True

            # 2. 土地所有權部
            if data.get("土地所有權部") and len(data["土地所有權部"]) > 0:
                df = self._create_land_ownership_sheet(
                    data["土地所有權部"],
                    lot_number,
                    source_file_str,
                    lot_id
                )
                df.to_excel(writer, sheet_name='土地所有權部', index=False)
                self._auto_adjust_column_width(writer.sheets['土地所有權部'], df)
                sheet_created = True

            # 3. 土地他項權利部
            if data.get("土地他項權利部") and len(data["土地他項權利部"]) > 0:
                df = self._create_land_rights_sheet(
                    data["土地他項權利部"],
                    lot_number,
                    source_file_str,
                    lot_id
                )
                df.to_excel(writer, sheet_name='土地他項權利部', index=False)
                self._auto_adjust_column_width(writer.sheets['土地他項權利部'], df)
                sheet_created = True

            # 4. 建物標示部（只有當有實際資料時才創建）
            building_title = data.get("建物標示部", {})
            if building_title and len(building_title) > 0:
                df = self._create_building_title_sheet(
                    building_title,
                    lot_number,
                    source_file_str,
                    transcript_type,
                    lot_id,
                    basic_info
                )
                df = _reorder_dynamic_columns(df)
                df.to_excel(writer, sheet_name='建物標示部', index=False)
                self._auto_adjust_column_width(writer.sheets['建物標示部'], df)
                sheet_created = True

            # 5. 建物所有權部
            if data.get("建物所有權部") and len(data["建物所有權部"]) > 0:
                df = self._create_building_ownership_sheet(
                    data["建物所有權部"],
                    lot_number,
                    source_file_str,
                    lot_id
                )
                df.to_excel(writer, sheet_name='建物所有權部', index=False)
                self._auto_adjust_column_width(writer.sheets['建物所有權部'], df)
                sheet_created = True

            # 6. 建物他項權利部
            if data.get("建物他項權利部") and len(data["建物他項權利部"]) > 0:
                df = self._create_building_rights_sheet(
                    data["建物他項權利部"],
                    lot_number,
                    source_file_str,
                    lot_id
                )
                df.to_excel(writer, sheet_name='建物他項權利部', index=False)
                self._auto_adjust_column_width(writer.sheets['建物他項權利部'], df)
                sheet_created = True

            # 如果沒有創建任何工作表，創建一個說明工作表
            if not sheet_created:
                df = pd.DataFrame({
                    "說明": ["此檔案沒有可顯示的資料"],
                    "檔案來源": [source_file_str],
                    "謄本類型": [transcript_type]
                })
                df.to_excel(writer, sheet_name='說明', index=False)

        return output_path

    def _create_land_title_sheet(self, title_data: Dict, lot_number: int,
                                  source_file: str, transcript_type: str,
                                  lot_id: str, basic_info: Dict) -> pd.DataFrame:
        """創建土地標示部工作表"""
        row = {
            "編號": lot_number,
            "源檔案": source_file,
            "謄本類型": transcript_type,
            "地號建號": lot_id,
            "查詢時間": basic_info.get("查詢時間", ""),
            "地號": title_data.get("地號", ""),
            "面積": title_data.get("面積", ""),
            "使用分區": title_data.get("使用分區", ""),
            "使用地類別": title_data.get("使用地類別", ""),
            "公告現值年月": title_data.get("公告現值年月", ""),
            "公告土地現值": title_data.get("公告土地現值", ""),
            "公告地價年月": title_data.get("公告地價年月", ""),
            "公告地價": title_data.get("公告地價", ""),
            "地上建物建號": title_data.get("地上建物建號", ""),
            "其他登記事項": title_data.get("其他登記事項", ""),
            "地價備註事項": title_data.get("地價備註事項", "")
        }

        return pd.DataFrame([row])

    def _create_land_ownership_sheet(self, ownership_data: List[Dict],
                                      lot_number: int, source_file: str,
                                      lot_id: str) -> pd.DataFrame:
        """創建土地所有權部工作表（前次移轉現值可能多筆，全部攤平輸出）"""
        # 先算各記錄的「前次移轉」筆數，取最大值讓欄位一致（序號1..N、歷次取得權利範圍1..N）
        def _rec_count(rec):
            c = rec.get("前次移轉現值或原規定")
            if c not in (None, ""):
                try:
                    return int(c)
                except (ValueError, TypeError):
                    pass
            td = rec.get("前次移轉現值或原規定地價", {})
            return 1 if isinstance(td, dict) and td else 0

        max_n = max([_rec_count(r) for r in ownership_data] + [1])

        rows = []
        for i, record in enumerate(ownership_data, 1):
            n = _rec_count(record)
            td = record.get("前次移轉現值或原規定地價", {})
            td = td if isinstance(td, dict) else {}

            row = {
                "編號": f"{lot_number}-{i}",
                "源檔案": source_file,
                "地號建號": lot_id,
                "記錄編號": record.get("記錄編號", f"{i:04d}"),
                "登記次序": record.get("登記次序", ""),
                "登記日期": record.get("登記日期", ""),
                "登記原因": record.get("登記原因", ""),
                "原因發生日期": record.get("原因發生日期", ""),
                "所有權人": record.get("所有權人", ""),
                "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                "出生日期": record.get("出生日期", ""),
                "住址": record.get("住址", ""),
                "管理者": record.get("管理者", ""),
                "管理者統一編號": record.get("管理者統一編號", ""),
                "管理者住址": record.get("管理者住址", ""),
                "權利範圍": record.get("權利範圍", ""),
                "權狀字號": record.get("權狀字號", ""),
                "當期申報地價": record.get("當期申報地價年月", "") + " " + record.get("當期申報地價", ""),
                "前次移轉現值或原規定": str(n),
            }
            # 前次移轉各筆：優先用 parser 攤平的索引欄位，缺值時回退舊巢狀 dict（僅第1筆）
            for k in range(1, max_n + 1):
                if k <= n:
                    序號 = record.get(f"序號{k}", "0001" if k == 1 else "")
                    年月 = record.get(f"年月{k}", td.get("年月", "") if k == 1 else "")
                    地價 = record.get(f"地價{k}", td.get("地價", "") if k == 1 else "")
                    歷次 = record.get(f"歷次取得權利範圍{k}",
                                      td.get("歷次取得權利範圍", "") if k == 1 else "")
                else:
                    序號 = 年月 = 地價 = 歷次 = ""
                row[f"序號{k}"] = 序號
                row[f"年月{k}"] = 年月
                row[f"地價{k}"] = 地價
                row[f"歷次取得權利範圍{k}"] = 歷次

            row["相關他項權利登記次序"] = record.get("相關他項權利登記次序", record.get("相關他項登記次序", ""))
            row["其他登記事項"] = record.get("其他登記事項", "")
            rows.append(row)

        return pd.DataFrame(rows)

    def _create_land_rights_sheet(self, rights_data: List[Dict],
                                   lot_number: int, source_file: str,
                                   lot_id: str) -> pd.DataFrame:
        """創建土地他項權利部工作表"""
        rows = []

        for i, record in enumerate(rights_data, 1):
            row = {
                "編號": f"{lot_number}-{i}",
                "源檔案": source_file,
                "地號建號": lot_id,
                "登記次序": record.get("登記次序", ""),
                "收件年期": record.get("收件年期", ""),
                "字號": record.get("字號", ""),
                "登記日期": record.get("登記日期", ""),
                "登記原因": record.get("登記原因", ""),
                "權利種類": record.get("權利種類", ""),
                "權利人": record.get("權利人", ""),
                "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                "住址": record.get("住址", ""),
                "債權額比例": record.get("債權額比例", ""),
                "擔保債權總金額": record.get("擔保債權總金額", ""),
                "擔保債權種類及範圍": record.get("擔保債權種類及範圍", ""),
                "擔保債權確定期日": record.get("擔保債權確定期日", ""),
                "清償日期": record.get("清償日期", ""),
                "利息(率)或地租": record.get("利息(率)或地租", ""),
                "遲延利息(率)": record.get("遲延利息(率)", ""),
                "違約金": record.get("違約金", ""),
                "其他擔保範圍約定": record.get("其他擔保範圍約定", ""),
                "權利標的": record.get("權利標的", ""),
                "標的登記次序": record.get("標的登記次序", ""),
                "設定權利範圍": record.get("設定權利範圍", ""),
                "設定義務人": record.get("設定義務人", ""),
                "證明書字號": record.get("證明書字號", ""),
                "共同擔保地號": record.get("共同擔保地號", ""),
                "其他登記事項": record.get("其他登記事項", "")
            }

            rows.append(row)

        return pd.DataFrame(rows)

    def _create_building_title_sheet(self, title_data: Dict, lot_number: int,
                                      source_file: str, transcript_type: str,
                                      lot_id: str, basic_info: Dict) -> pd.DataFrame:
        """創建建物標示部工作表"""
        row = {
            "編號": lot_number,
            "源檔案": source_file,
            "謄本類型": transcript_type,
            "地號建號": lot_id,
            "查詢時間": basic_info.get("查詢時間", ""),
            "縣市": title_data.get("縣市", "") or basic_info.get("縣市", ""),
            "鄉鎮市區": title_data.get("鄉鎮市區", "") or basic_info.get("鄉鎮市區", ""),
            "地段": title_data.get("地段", "") or basic_info.get("地段", ""),
            "建號": title_data.get("建號", ""),
            "登記日期": title_data.get("登記日期", ""),
            "登記原因": title_data.get("登記原因", ""),
            "建物門牌": title_data.get("建物門牌", ""),
            "建物坐落地號": title_data.get("建物坐落地號", ""),
            "主要用途": title_data.get("主要用途", ""),
            "主要建材": title_data.get("主要建材", ""),
            "層數": title_data.get("層數", ""),
            "總面積": title_data.get("總面積", ""),
        }

        # 處理層次（可能有多筆）
        層次列表 = title_data.get("層次", [])
        if isinstance(層次列表, list):
            for i, item in enumerate(層次列表, 1):
                row[f"層次{i}"] = item.get("層次", "") if isinstance(item, dict) else item
                row[f"層次面積{i}"] = item.get("面積", "") if isinstance(item, dict) else ""
        else:
            # 舊格式：單一字串
            row["層次1"] = 層次列表
            row["層次面積1"] = title_data.get("層次面積", "")

        # 處理附屬建物（可能有多筆）
        附屬建物 = title_data.get("附屬建物", [])
        if isinstance(附屬建物, list):
            for i, item in enumerate(附屬建物, 1):
                row[f"附屬建物用途{i}"] = item.get("用途", "")
                row[f"附屬建物面積{i}"] = item.get("面積", "")

        # 處理共有部分/共同使用（可能有多筆）
        共有部分 = title_data.get("共有部分", [])
        if isinstance(共有部分, list):
            for i, item in enumerate(共有部分, 1):
                row[f"共同使用建號{i}"] = item.get("建號", "")
                row[f"共同使用權利範圍{i}"] = item.get("權利範圍", "")
                row[f"共同使用面積{i}"] = item.get("面積", "")
                row[f"共同使用其他登記事項{i}"] = item.get("其他登記事項", "")

        # 處理停車位（可能有多筆）
        停車位 = title_data.get("停車位", [])
        if isinstance(停車位, list):
            for i, item in enumerate(停車位, 1):
                row[f"車位編號{i}"] = item.get("編號", "")
                row[f"車位權利範圍{i}"] = item.get("權利範圍", "")

        # 其他欄位
        row["建築完成日期"] = title_data.get("建築完成日期", "")
        row["標示部其他登記事項"] = title_data.get("其他登記事項", "")

        return pd.DataFrame([row])

    def _create_building_ownership_sheet(self, ownership_data: List[Dict],
                                          lot_number: int, source_file: str,
                                          lot_id: str) -> pd.DataFrame:
        """創建建物所有權部工作表"""
        rows = []

        for i, record in enumerate(ownership_data, 1):
            row = {
                "編號": f"{lot_number}-{i}",
                "源檔案": source_file,
                "地號建號": lot_id,
                "記錄編號": record.get("記錄編號", f"{i:04d}"),
                "登記次序": record.get("登記次序", ""),
                "登記日期": record.get("登記日期", ""),
                "登記原因": record.get("登記原因", ""),
                "所有權人": record.get("所有權人", ""),
                "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                "住址": record.get("住址", ""),
                "管理者": record.get("管理者", ""),
                "管理者統一編號": record.get("管理者統一編號", ""),
                "權利範圍": record.get("權利範圍", ""),
                "權狀字號": record.get("權狀字號", ""),
                "其他登記事項": record.get("其他登記事項", "")
            }

            rows.append(row)

        return pd.DataFrame(rows)

    def _create_building_rights_sheet(self, rights_data: List[Dict],
                                       lot_number: int, source_file: str,
                                       lot_id: str) -> pd.DataFrame:
        """創建建物他項權利部工作表"""
        rows = []

        for i, record in enumerate(rights_data, 1):
            row = {
                "編號": f"{lot_number}-{i}",
                "源檔案": source_file,
                "地號建號": lot_id,
                "登記次序": record.get("登記次序", record.get("他項登記次序", "")),
                "收件年期": record.get("收件年期", ""),
                "字號": record.get("字號", ""),
                "登記日期": record.get("登記日期", ""),
                "登記原因": record.get("登記原因", ""),
                "權利種類": record.get("權利種類", ""),
                "權利人": record.get("權利人", ""),
                "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                "住址": record.get("住址", ""),
                "債權額比例": record.get("債權額比例", ""),
                "擔保債權總金額": record.get("擔保債權總金額", ""),
                "擔保債權種類及範圍": record.get("擔保債權種類及範圍", ""),
                "擔保債權確定期日": record.get("擔保債權確定期日", ""),
                "清償日期": record.get("清償日期", ""),
                "利息(率)或地租": record.get("利息(率)或地租", ""),
                "遲延利息(率)": record.get("遲延利息(率)", ""),
                "違約金": record.get("違約金", ""),
                "其他擔保範圍約定": record.get("其他擔保範圍約定", ""),
                "權利標的": record.get("權利標的", ""),
                "標的登記次序": record.get("標的登記次序", ""),
                "設定權利範圍": record.get("設定權利範圍", ""),
                "證明書字號": record.get("證明書字號", ""),
                "設定義務人": record.get("設定義務人", ""),
                "共同擔保地號": record.get("共同擔保地號", ""),
                "共同擔保建號": record.get("共同擔保建號", ""),
                "其他登記事項": record.get("其他登記事項", "")
            }

            rows.append(row)

        return pd.DataFrame(rows)

    def _auto_adjust_column_width(self, worksheet, dataframe):
        """自動調整 Excel 欄位寬度"""
        for column in dataframe:
            column_length = max(
                dataframe[column].astype(str).map(len).max(),  # 資料最大長度
                len(str(column))  # 欄位名稱長度
            )
            # 設定欄寬（加一些邊距，最小寬度 8，最大寬度 50）
            col_width = min(max(column_length + 2, 8), 50)

            # 取得欄位字母（A, B, C...）
            col_letter = worksheet.cell(row=1, column=dataframe.columns.get_loc(column) + 1).column_letter
            worksheet.column_dimensions[col_letter].width = col_width


def create_all_lots_summary_excel(all_lots_data: List[Dict], output_path: str) -> str:
    """
    創建所有地號的總覽 Excel（多工作表結構）

    Args:
        all_lots_data: 所有地號的資料列表
        output_path: 輸出檔案路徑

    Returns:
        輸出檔案的完整路徑
    """
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    writer_instance = TelereportOutputWriter()

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # 1. 土地標示部（彙總所有地號，只處理有實際資料的）
        land_title_rows = []
        for i, lot_data in enumerate(all_lots_data, 1):
            title_section = lot_data.get("土地標示部", {})
            # 只有當土地標示部有實際資料時才添加行
            if not title_section or len(title_section) == 0:
                continue

            basic_info = lot_data.get("基本資訊", {})
            source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
            source_file_str = ", ".join(source_files) if source_files else ""

            row = {
                "編號": len(land_title_rows) + 1,  # 使用實際行數作為編號
                "源檔案": source_file_str,
                "謄本類型": lot_data.get("謄本類型", ""),
                "地號建號": basic_info.get("地號建號", ""),
                "查詢時間": basic_info.get("查詢時間", ""),
                "地號": title_section.get("地號", ""),
                "面積": title_section.get("面積", ""),
                "使用分區": title_section.get("使用分區", ""),
                "使用地類別": title_section.get("使用地類別", ""),
                "公告現值年月": title_section.get("公告現值年月", ""),
                "公告土地現值": title_section.get("公告土地現值", ""),
                "公告地價年月": title_section.get("公告地價年月", ""),
                "公告地價": title_section.get("公告地價", ""),
                "地上建物建號": title_section.get("地上建物建號", ""),
                "其他登記事項": title_section.get("其他登記事項", ""),
                "地價備註事項": title_section.get("地價備註事項", "")
            }
            land_title_rows.append(row)

        if land_title_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_title_rows))
            df.to_excel(writer, sheet_name='土地標示部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地標示部'], df)

        # 2. 土地所有權部（彙總所有地號的所有記錄；前次移轉現值可能多筆，全部攤平）
        def _own_count(rec):
            c = rec.get("前次移轉現值或原規定")
            if c not in (None, ""):
                try:
                    return int(c)
                except (ValueError, TypeError):
                    pass
            td = rec.get("前次移轉現值或原規定地價", {})
            return 1 if isinstance(td, dict) and td else 0

        # 先掃過所有記錄取最大筆數，讓欄位一致（序號1..N、歷次取得權利範圍1..N）
        _own_max_n = 1
        for lot_data in all_lots_data:
            for rec in lot_data.get("土地所有權部", []):
                _own_max_n = max(_own_max_n, _own_count(rec))

        land_ownership_rows = []
        for lot_idx, lot_data in enumerate(all_lots_data, 1):
            basic_info = lot_data.get("基本資訊", {})
            ownership_section = lot_data.get("土地所有權部", [])
            source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
            source_file_str = ", ".join(source_files) if source_files else ""
            lot_id = basic_info.get("地號建號", "")

            for rec_idx, record in enumerate(ownership_section, 1):
                n = _own_count(record)
                td = record.get("前次移轉現值或原規定地價", {})
                td = td if isinstance(td, dict) else {}

                row = {
                    "編號": f"{lot_idx}-{rec_idx}",
                    "源檔案": source_file_str,
                    "地號建號": lot_id,
                    "記錄編號": record.get("記錄編號", f"{rec_idx:04d}"),
                    "登記次序": record.get("登記次序", ""),
                    "登記日期": record.get("登記日期", ""),
                    "登記原因": record.get("登記原因", ""),
                    "原因發生日期": record.get("原因發生日期", ""),
                    "所有權人": record.get("所有權人", ""),
                    "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                    "出生日期": record.get("出生日期", ""),
                    "住址": record.get("住址", ""),
                    "權利範圍": record.get("權利範圍", ""),
                    "權狀字號": record.get("權狀字號", ""),
                    "當期申報地價": record.get("當期申報地價年月", "") + " " + record.get("當期申報地價", ""),
                    "前次移轉現值或原規定": str(n),
                }
                for k in range(1, _own_max_n + 1):
                    if k <= n:
                        row[f"序號{k}"] = record.get(f"序號{k}", "0001" if k == 1 else "")
                        row[f"年月{k}"] = record.get(f"年月{k}", td.get("年月", "") if k == 1 else "")
                        row[f"地價{k}"] = record.get(f"地價{k}", td.get("地價", "") if k == 1 else "")
                        row[f"歷次取得權利範圍{k}"] = record.get(
                            f"歷次取得權利範圍{k}", td.get("歷次取得權利範圍", "") if k == 1 else "")
                    else:
                        row[f"序號{k}"] = row[f"年月{k}"] = row[f"地價{k}"] = row[f"歷次取得權利範圍{k}"] = ""
                row["相關他項權利登記次序"] = record.get("相關他項權利登記次序", record.get("相關他項登記次序", ""))
                row["其他登記事項"] = record.get("其他登記事項", "")
                land_ownership_rows.append(row)

        if land_ownership_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_ownership_rows))
            df.to_excel(writer, sheet_name='土地所有權部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地所有權部'], df)

        # 3. 土地他項權利部（彙總所有地號的所有記錄）
        land_rights_rows = []
        for lot_idx, lot_data in enumerate(all_lots_data, 1):
            basic_info = lot_data.get("基本資訊", {})
            rights_section = lot_data.get("土地他項權利部", [])
            source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
            source_file_str = ", ".join(source_files) if source_files else ""
            lot_id = basic_info.get("地號建號", "")

            for rec_idx, record in enumerate(rights_section, 1):
                row = {
                    "編號": f"{lot_idx}-{rec_idx}",
                    "源檔案": source_file_str,
                    "地號建號": lot_id,
                    "收件年期": record.get("收件年期", ""),
                    "字號": record.get("字號", ""),
                    "登記日期": record.get("登記日期", ""),
                    "登記原因": record.get("登記原因", ""),
                    "權利種類": record.get("權利種類", ""),
                    "權利人": record.get("權利人", ""),
                    "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                    "住址": record.get("住址", ""),
                    "債權額比例": record.get("債權額比例", ""),
                    "擔保債權總金額": record.get("擔保債權總金額", ""),
                    "設定義務人": record.get("設定義務人", ""),
                    "其他登記事項": record.get("其他登記事項", "")
                }
                land_rights_rows.append(row)

        if land_rights_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_rights_rows))
            df.to_excel(writer, sheet_name='土地他項權利部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地他項權利部'], df)

        # 4. 建物標示部（如有建物資料，只處理有實際資料的）
        building_title_rows = []
        for lot_idx, lot_data in enumerate(all_lots_data, 1):
            basic_info = lot_data.get("基本資訊", {})
            building_title = lot_data.get("建物標示部", {})
            # 只有當建物標示部有實際資料時才添加行
            if building_title and len(building_title) > 0:
                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""

                row = {
                    "編號": len(building_title_rows) + 1,  # 使用實際行數作為編號
                    "源檔案": source_file_str,
                    "謄本類型": lot_data.get("謄本類型", ""),
                    "地號建號": basic_info.get("地號建號", ""),
                    "查詢時間": basic_info.get("查詢時間", ""),
                    "縣市": building_title.get("縣市", "") or basic_info.get("縣市", ""),
                    "鄉鎮市區": building_title.get("鄉鎮市區", "") or basic_info.get("鄉鎮市區", ""),
                    "地段": building_title.get("地段", "") or basic_info.get("地段", ""),
                    "建號": building_title.get("建號", ""),
                    "登記日期": building_title.get("登記日期", ""),
                    "登記原因": building_title.get("登記原因", ""),
                    "建物門牌": building_title.get("建物門牌", ""),
                    "建物坐落地號": building_title.get("建物坐落地號", ""),
                    "主要用途": building_title.get("主要用途", ""),
                    "主要建材": building_title.get("主要建材", ""),
                    "層數": building_title.get("層數", ""),
                    "總面積": building_title.get("總面積", ""),
                }

                # 處理層次（可能有多筆）
                層次列表 = building_title.get("層次", [])
                if isinstance(層次列表, list):
                    for i, item in enumerate(層次列表, 1):
                        row[f"層次{i}"] = item.get("層次", "") if isinstance(item, dict) else item
                        row[f"層次面積{i}"] = item.get("面積", "") if isinstance(item, dict) else ""
                else:
                    row["層次1"] = 層次列表
                    row["層次面積1"] = building_title.get("層次面積", "")

                # 處理附屬建物（可能有多筆）
                附屬建物 = building_title.get("附屬建物", [])
                if isinstance(附屬建物, list):
                    for i, item in enumerate(附屬建物, 1):
                        row[f"附屬建物用途{i}"] = item.get("用途", "")
                        row[f"附屬建物面積{i}"] = item.get("面積", "")

                # 處理共有部分/共同使用（可能有多筆）
                共有部分 = building_title.get("共有部分", [])
                if isinstance(共有部分, list):
                    for i, item in enumerate(共有部分, 1):
                        row[f"共同使用建號{i}"] = item.get("建號", "")
                        row[f"共同使用權利範圍{i}"] = item.get("權利範圍", "")
                        row[f"共同使用面積{i}"] = item.get("面積", "")
                        row[f"共同使用其他登記事項{i}"] = item.get("其他登記事項", "")

                # 處理停車位（可能有多筆）
                停車位 = building_title.get("停車位", [])
                if isinstance(停車位, list):
                    for i, item in enumerate(停車位, 1):
                        row[f"車位編號{i}"] = item.get("編號", "")
                        row[f"車位權利範圍{i}"] = item.get("權利範圍", "")

                row["建築完成日期"] = building_title.get("建築完成日期", "")
                row["標示部其他登記事項"] = building_title.get("其他登記事項", "")

                building_title_rows.append(row)

        if building_title_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_title_rows))
            df.to_excel(writer, sheet_name='建物標示部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物標示部'], df)

        # 5. 建物所有權部（彙總所有地號的所有記錄）
        building_ownership_rows = []
        for lot_idx, lot_data in enumerate(all_lots_data, 1):
            basic_info = lot_data.get("基本資訊", {})
            building_ownership = lot_data.get("建物所有權部", [])
            source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
            source_file_str = ", ".join(source_files) if source_files else ""
            lot_id = basic_info.get("地號建號", "")

            for rec_idx, record in enumerate(building_ownership, 1):
                row = {
                    "編號": f"{lot_idx}-{rec_idx}",
                    "源檔案": source_file_str,
                    "地號建號": lot_id,
                    "記錄編號": record.get("記錄編號", f"{rec_idx:04d}"),
                    "登記次序": record.get("登記次序", ""),
                    "登記日期": record.get("登記日期", ""),
                    "登記原因": record.get("登記原因", ""),
                    "所有權人": record.get("所有權人", ""),
                    "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                    "住址": record.get("住址", ""),
                    "權利範圍": record.get("權利範圍", ""),
                    "權狀字號": record.get("權狀字號", ""),
                    "其他登記事項": record.get("其他登記事項", "")
                }
                building_ownership_rows.append(row)

        if building_ownership_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_ownership_rows))
            df.to_excel(writer, sheet_name='建物所有權部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物所有權部'], df)

        # 6. 建物他項權利部（彙總所有地號的所有記錄）
        building_rights_rows = []
        for lot_idx, lot_data in enumerate(all_lots_data, 1):
            basic_info = lot_data.get("基本資訊", {})
            building_rights = lot_data.get("建物他項權利部", [])
            source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
            source_file_str = ", ".join(source_files) if source_files else ""
            lot_id = basic_info.get("地號建號", "")

            for rec_idx, record in enumerate(building_rights, 1):
                row = {
                    "編號": f"{lot_idx}-{rec_idx}",
                    "源檔案": source_file_str,
                    "地號建號": lot_id,
                    "登記次序": record.get("登記次序", record.get("他項登記次序", "")),
                    "收件年期": record.get("收件年期", ""),
                    "字號": record.get("字號", ""),
                    "登記日期": record.get("登記日期", ""),
                    "登記原因": record.get("登記原因", ""),
                    "權利種類": record.get("權利種類", ""),
                    "權利人": record.get("權利人", ""),
                    "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                    "住址": record.get("住址", ""),
                    "債權額比例": record.get("債權額比例", ""),
                    "擔保債權總金額": record.get("擔保債權總金額", ""),
                    "擔保債權種類及範圍": record.get("擔保債權種類及範圍", ""),
                    "擔保債權確定期日": record.get("擔保債權確定期日", ""),
                    "清償日期": record.get("清償日期", ""),
                    "利息(率)或地租": record.get("利息(率)或地租", ""),
                    "遲延利息(率)": record.get("遲延利息(率)", ""),
                    "違約金": record.get("違約金", ""),
                    "其他擔保範圍約定": record.get("其他擔保範圍約定", ""),
                    "權利標的": record.get("權利標的", ""),
                    "標的登記次序": record.get("標的登記次序", ""),
                    "設定權利範圍": record.get("設定權利範圍", ""),
                    "證明書字號": record.get("證明書字號", ""),
                    "設定義務人": record.get("設定義務人", ""),
                    "共同擔保地號": record.get("共同擔保地號", ""),
                    "共同擔保建號": record.get("共同擔保建號", ""),
                    "其他登記事項": record.get("其他登記事項", "")
                }
                building_rights_rows.append(row)

        if building_rights_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_rights_rows))
            df.to_excel(writer, sheet_name='建物他項權利部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物他項權利部'], df)

    return output_path


def create_global_summary_excel(all_segments_data: Dict[str, List[Dict]], output_path: str) -> str:
    """
    創建跨地段的全局總覽 Excel（多工作表結構 + 彙整工作表）

    Args:
        all_segments_data: 所有地段的資料字典，格式為 {segment_name: [lots_data]}
        output_path: 輸出檔案路徑

    Returns:
        輸出檔案的完整路徑
    """
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    writer_instance = TelereportOutputWriter()

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # 1. 土地標示部（彙總所有地段的所有地號，只處理土地謄本）
        land_title_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                # 只處理土地謄本，跳過建物謄本
                transcript_type = lot_data.get("謄本類型", "")
                if "建物" in transcript_type:
                    continue

                # 確認有土地標示部資料
                title_section = lot_data.get("土地標示部", {})
                if not title_section:
                    continue

                basic_info = lot_data.get("基本資訊", {})
                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""

                row = {
                    "編號": global_idx,
                    "地段名稱": segment_name,
                    "源檔案": source_file_str,
                    "謄本類型": transcript_type,
                    "地號建號": basic_info.get("地號建號", ""),
                    "查詢時間": basic_info.get("查詢時間", ""),
                    "地號": title_section.get("地號", ""),
                    "面積": title_section.get("面積", ""),
                    "使用分區": title_section.get("使用分區", ""),
                    "使用地類別": title_section.get("使用地類別", ""),
                    "公告現值年月": title_section.get("公告現值年月", ""),
                    "公告土地現值": title_section.get("公告土地現值", ""),
                    "公告地價年月": title_section.get("公告地價年月", ""),
                    "公告地價": title_section.get("公告地價", ""),
                    "地上建物建號": title_section.get("地上建物建號", ""),
                    "其他登記事項": title_section.get("其他登記事項", ""),
                    "地價備註事項": title_section.get("地價備註事項", "")
                }
                land_title_rows.append(row)
                global_idx += 1

        if land_title_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_title_rows))
            df.to_excel(writer, sheet_name='土地標示部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地標示部'], df)

        # 2. 土地所有權部（彙總所有地段的所有地號的所有記錄，只處理土地謄本）
        land_ownership_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                # 只處理土地謄本，跳過建物謄本
                transcript_type = lot_data.get("謄本類型", "")
                if "建物" in transcript_type:
                    continue

                basic_info = lot_data.get("基本資訊", {})
                ownership_section = lot_data.get("土地所有權部", [])
                if not ownership_section:
                    continue

                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""
                lot_id = basic_info.get("地號建號", "")

                for rec_idx, record in enumerate(ownership_section, 1):
                    transfer_data = record.get("前次移轉現值或原規定地價", {})
                    transfer_count = "1" if transfer_data else "0"
                    year_month = transfer_data.get("年月", "") if isinstance(transfer_data, dict) else ""
                    price = transfer_data.get("地價", "") if isinstance(transfer_data, dict) else ""

                    row = {
                        "編號": global_idx,
                        "地段名稱": segment_name,
                        "源檔案": source_file_str,
                        "地號建號": lot_id,
                        "記錄編號": record.get("記錄編號", f"{rec_idx:04d}"),
                        "登記次序": record.get("登記次序", ""),
                        "登記日期": record.get("登記日期", ""),
                        "登記原因": record.get("登記原因", ""),
                        "原因發生日期": record.get("原因發生日期", ""),
                        "所有權人": record.get("所有權人", ""),
                        "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                        "出生日期": record.get("出生日期", ""),
                        "住址": record.get("住址", ""),
                        "管理者": record.get("管理者", ""),
                        "管理者統一編號": record.get("管理者統一編號", ""),
                        "管理者住址": record.get("管理者住址", ""),
                        "權利範圍": record.get("權利範圍", ""),
                        "權狀字號": record.get("權狀字號", ""),
                        "當期申報地價": record.get("當期申報地價年月", "") + " " + record.get("當期申報地價", ""),
                        "前次移轉現值或原規定": transfer_count,
                        "序號1": "0001" if transfer_data else "",
                        "年月1": year_month,
                        "地價1": price,
                        "歷次取得權利範圍1": transfer_data.get("歷次取得權利範圍", "") if isinstance(transfer_data, dict) else "",
                        "相關他項權利登記次序": record.get("相關他項權利登記次序", record.get("相關他項登記次序", "")),
                        "其他登記事項": record.get("其他登記事項", "")
                    }
                    land_ownership_rows.append(row)
                    global_idx += 1

        if land_ownership_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_ownership_rows))
            df.to_excel(writer, sheet_name='土地所有權部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地所有權部'], df)

        # 3. 土地他項權利部（彙總所有地段的所有地號的所有記錄，只處理土地謄本）
        land_rights_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                # 只處理土地謄本，跳過建物謄本
                transcript_type = lot_data.get("謄本類型", "")
                if "建物" in transcript_type:
                    continue

                basic_info = lot_data.get("基本資訊", {})
                rights_section = lot_data.get("土地他項權利部", [])
                if not rights_section:
                    continue

                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""
                lot_id = basic_info.get("地號建號", "")

                for rec_idx, record in enumerate(rights_section, 1):
                    row = {
                        "編號": global_idx,
                        "地段名稱": segment_name,
                        "源檔案": source_file_str,
                        "地號建號": lot_id,
                        "收件年期": record.get("收件年期", ""),
                        "字號": record.get("字號", ""),
                        "登記日期": record.get("登記日期", ""),
                        "登記原因": record.get("登記原因", ""),
                        "權利種類": record.get("權利種類", ""),
                        "權利人": record.get("權利人", ""),
                        "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                        "住址": record.get("住址", ""),
                        "債權額比例": record.get("債權額比例", ""),
                        "擔保債權總金額": record.get("擔保債權總金額", ""),
                        "設定義務人": record.get("設定義務人", ""),
                        "其他登記事項": record.get("其他登記事項", "")
                    }
                    land_rights_rows.append(row)
                    global_idx += 1

        if land_rights_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_rights_rows))
            df.to_excel(writer, sheet_name='土地他項權利部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地他項權利部'], df)

        # 4. 建物標示部（如有建物資料）
        building_title_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                basic_info = lot_data.get("基本資訊", {})
                building_title = lot_data.get("建物標示部", {})
                if building_title:
                    source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                    source_file_str = ", ".join(source_files) if source_files else ""

                    row = {
                        "編號": global_idx,
                        "源檔案": source_file_str,
                        "謄本類型": lot_data.get("謄本類型", ""),
                        "地號建號": basic_info.get("地號建號", ""),
                        "查詢時間": basic_info.get("查詢時間", ""),
                        "縣市": building_title.get("縣市", "") or basic_info.get("縣市", ""),
                        "鄉鎮市區": building_title.get("鄉鎮市區", "") or basic_info.get("鄉鎮市區", ""),
                        "地段": building_title.get("地段", "") or segment_name,
                        "建號": building_title.get("建號", ""),
                        "登記日期": building_title.get("登記日期", ""),
                        "登記原因": building_title.get("登記原因", ""),
                        "建物門牌": building_title.get("建物門牌", ""),
                        "建物坐落地號": building_title.get("建物坐落地號", ""),
                        "主要用途": building_title.get("主要用途", ""),
                        "主要建材": building_title.get("主要建材", ""),
                        "層數": building_title.get("層數", ""),
                        "總面積": building_title.get("總面積", ""),
                    }

                    # 處理層次（可能有多筆）
                    層次列表 = building_title.get("層次", [])
                    if isinstance(層次列表, list):
                        for i, item in enumerate(層次列表, 1):
                            row[f"層次{i}"] = item.get("層次", "") if isinstance(item, dict) else item
                            row[f"層次面積{i}"] = item.get("面積", "") if isinstance(item, dict) else ""
                    else:
                        row["層次1"] = 層次列表
                        row["層次面積1"] = building_title.get("層次面積", "")

                    # 處理附屬建物（可能有多筆）
                    附屬建物 = building_title.get("附屬建物", [])
                    if isinstance(附屬建物, list):
                        for i, item in enumerate(附屬建物, 1):
                            row[f"附屬建物用途{i}"] = item.get("用途", "")
                            row[f"附屬建物面積{i}"] = item.get("面積", "")

                    # 處理共有部分/共同使用（可能有多筆）
                    共有部分 = building_title.get("共有部分", [])
                    if isinstance(共有部分, list):
                        for i, item in enumerate(共有部分, 1):
                            row[f"共同使用建號{i}"] = item.get("建號", "")
                            row[f"共同使用權利範圍{i}"] = item.get("權利範圍", "")
                            row[f"共同使用面積{i}"] = item.get("面積", "")
                            row[f"共同使用其他登記事項{i}"] = item.get("其他登記事項", "")

                    # 處理停車位（可能有多筆）
                    停車位 = building_title.get("停車位", [])
                    if isinstance(停車位, list):
                        for i, item in enumerate(停車位, 1):
                            row[f"車位編號{i}"] = item.get("編號", "")
                            row[f"車位權利範圍{i}"] = item.get("權利範圍", "")

                    row["建築完成日期"] = building_title.get("建築完成日期", "")
                    row["標示部其他登記事項"] = building_title.get("其他登記事項", "")

                    building_title_rows.append(row)
                    global_idx += 1

        if building_title_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_title_rows))
            df.to_excel(writer, sheet_name='建物標示部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物標示部'], df)

        # 5. 建物所有權部（彙總所有地段的所有地號的所有記錄）
        building_ownership_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                basic_info = lot_data.get("基本資訊", {})
                building_ownership = lot_data.get("建物所有權部", [])
                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""
                lot_id = basic_info.get("地號建號", "")

                for rec_idx, record in enumerate(building_ownership, 1):
                    row = {
                        "編號": global_idx,
                        "地段名稱": segment_name,
                        "源檔案": source_file_str,
                        "地號建號": lot_id,
                        "記錄編號": record.get("記錄編號", f"{rec_idx:04d}"),
                        "登記次序": record.get("登記次序", ""),
                        "登記日期": record.get("登記日期", ""),
                        "登記原因": record.get("登記原因", ""),
                        "所有權人": record.get("所有權人", ""),
                        "統一編號": record.get("所有權人統一編號", record.get("統一編號", "")),
                        "住址": record.get("住址", ""),
                        "權利範圍": record.get("權利範圍", ""),
                        "權狀字號": record.get("權狀字號", ""),
                        "其他登記事項": record.get("其他登記事項", "")
                    }
                    building_ownership_rows.append(row)
                    global_idx += 1

        if building_ownership_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_ownership_rows))
            df.to_excel(writer, sheet_name='建物所有權部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物所有權部'], df)

        # 6. 建物他項權利部（彙總所有地段的所有地號的所有記錄）
        building_rights_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                basic_info = lot_data.get("基本資訊", {})
                building_rights = lot_data.get("建物他項權利部", [])
                source_files = lot_data.get("處理資訊", {}).get("來源檔案", [])
                source_file_str = ", ".join(source_files) if source_files else ""
                lot_id = basic_info.get("地號建號", "")

                for rec_idx, record in enumerate(building_rights, 1):
                    row = {
                        "編號": global_idx,
                        "地段名稱": segment_name,
                        "源檔案": source_file_str,
                        "地號建號": lot_id,
                        "登記次序": record.get("登記次序", record.get("他項登記次序", "")),
                        "收件年期": record.get("收件年期", ""),
                        "字號": record.get("字號", ""),
                        "登記日期": record.get("登記日期", ""),
                        "登記原因": record.get("登記原因", ""),
                        "權利種類": record.get("權利種類", ""),
                        "權利人": record.get("權利人", ""),
                        "統一編號": record.get("權利人統一編號", record.get("統一編號", "")),
                        "住址": record.get("住址", ""),
                        "債權額比例": record.get("債權額比例", ""),
                        "擔保債權總金額": record.get("擔保債權總金額", ""),
                        "擔保債權種類及範圍": record.get("擔保債權種類及範圍", ""),
                        "擔保債權確定期日": record.get("擔保債權確定期日", ""),
                        "清償日期": record.get("清償日期", ""),
                        "利息(率)或地租": record.get("利息(率)或地租", ""),
                        "遲延利息(率)": record.get("遲延利息(率)", ""),
                        "違約金": record.get("違約金", ""),
                        "其他擔保範圍約定": record.get("其他擔保範圍約定", ""),
                        "權利標的": record.get("權利標的", ""),
                        "標的登記次序": record.get("標的登記次序", ""),
                        "設定權利範圍": record.get("設定權利範圍", ""),
                        "證明書字號": record.get("證明書字號", ""),
                        "設定義務人": record.get("設定義務人", ""),
                        "共同擔保地號": record.get("共同擔保地號", ""),
                        "共同擔保建號": record.get("共同擔保建號", ""),
                        "其他登記事項": record.get("其他登記事項", "")
                    }
                    building_rights_rows.append(row)
                    global_idx += 1

        if building_rights_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_rights_rows))
            df.to_excel(writer, sheet_name='建物他項權利部', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物他項權利部'], df)

        # 7. 土地彙整工作表（關鍵資訊摘要 - 只處理土地謄本）
        land_summary_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                # 只處理土地謄本，跳過建物謄本
                transcript_type = lot_data.get("謄本類型", "")
                if "建物" in transcript_type:
                    continue

                basic_info = lot_data.get("基本資訊", {})
                title_section = lot_data.get("土地標示部", {})
                if not title_section:
                    continue

                ownership_section = lot_data.get("土地所有權部", [])

                # 取第一筆所有權人資料（通常是主要所有權人）
                primary_owner = ownership_section[0] if ownership_section else {}

                row = {
                    "編號": global_idx,
                    "地段名稱": segment_name,
                    "地號建號": basic_info.get("地號建號", ""),
                    "地號": title_section.get("地號", ""),
                    "面積": title_section.get("面積", ""),
                    "公告土地現值": title_section.get("公告土地現值", ""),
                    "公告地價": title_section.get("公告地價", ""),
                    "所有權人": primary_owner.get("所有權人", ""),
                    "統一編號": primary_owner.get("所有權人統一編號", primary_owner.get("統一編號", "")),
                    "住址": primary_owner.get("住址", ""),
                    "權利範圍": primary_owner.get("權利範圍", ""),
                    "登記日期": primary_owner.get("登記日期", ""),
                    "登記原因": primary_owner.get("登記原因", ""),
                    "使用分區": title_section.get("使用分區", ""),
                    "使用地類別": title_section.get("使用地類別", "")
                }
                land_summary_rows.append(row)
                global_idx += 1

        if land_summary_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(land_summary_rows))
            df.to_excel(writer, sheet_name='土地彙整', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['土地彙整'], df)

        # 8. 建物彙整工作表（關鍵資訊摘要 - 只處理建物謄本）
        building_summary_rows = []
        global_idx = 1
        for segment_name, lots_data in all_segments_data.items():
            for lot_data in lots_data:
                # 只處理建物謄本，跳過土地謄本
                transcript_type = lot_data.get("謄本類型", "")
                if "建物" not in transcript_type:
                    continue

                basic_info = lot_data.get("基本資訊", {})
                title_section = lot_data.get("建物標示部", {})
                if not title_section:
                    continue

                ownership_section = lot_data.get("建物所有權部", [])

                # 取第一筆所有權人資料（通常是主要所有權人）
                primary_owner = ownership_section[0] if ownership_section else {}

                row = {
                    "編號": global_idx,
                    "地段名稱": segment_name,
                    "地號建號": basic_info.get("地號建號", ""),
                    "建號": title_section.get("建號", ""),
                    "建物門牌": title_section.get("建物門牌", ""),
                    "建物坐落地號": title_section.get("建物坐落地號", ""),
                    "主要用途": title_section.get("主要用途", ""),
                    "主要建材": title_section.get("主要建材", ""),
                    "建築完成日期": title_section.get("建築完成日期", ""),
                    "層數": title_section.get("層數", ""),
                    "總面積": title_section.get("總面積", ""),
                    "所有權人": primary_owner.get("所有權人", ""),
                    "統一編號": primary_owner.get("統一編號", ""),
                    "住址": primary_owner.get("住址", ""),
                    "權利範圍": primary_owner.get("權利範圍", ""),
                    "登記日期": primary_owner.get("登記日期", ""),
                    "登記原因": primary_owner.get("登記原因", "")
                }
                building_summary_rows.append(row)
                global_idx += 1

        if building_summary_rows:
            df = _reorder_dynamic_columns(pd.DataFrame(building_summary_rows))
            df.to_excel(writer, sheet_name='建物彙整', index=False)
            writer_instance._auto_adjust_column_width(writer.sheets['建物彙整'], df)

    return output_path
