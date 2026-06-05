"""
電傳謄本多檔案合併器
====================

功能：
- 按地號分組 PDF 檔案
- 識別各檔案的區段類型（土地標示部、土地所有權部等）
- 合併同一地號的多個 PDF 成一筆完整資料

建立日期：2025-11-16
"""

import os
import re
from typing import Dict, List, Tuple
from collections import defaultdict


class TelereportFileMerger:
    """電傳謄本檔案合併器"""

    def __init__(self):
        """初始化"""
        pass

    def extract_lot_number_from_filename(self, filename: str) -> Tuple[str, str, str]:
        """
        從檔名提取地號資訊

        檔名格式範例：
        - 高雄市鳥松區華美段-0777-土地標示部.pdf
        - 臺中市大雅區自立段-963-土地所有權部.pdf
        - 臺北市南港區經貿段-147-土地所有權部2-1.pdf
        - 高雄市大寮區磚子磘段-4750-2-土地所有權部.pdf (變異格式)
        - 高雄市苓雅區翁公園段-3163-3-土地標示部.pdf (變異格式)
        - 高雄市鳥松區華美段 1077-0026地號.pdf (空格分隔格式)
        - 高雄市鳥松區華美段 1077-0026地號2-1.pdf (空格分隔+編號格式)

        Args:
            filename: 檔案名稱

        Returns:
            (地段, 地號, 區段類型) 或 (None, None, None)
        """
        # 移除 .pdf 副檔名
        name = filename.replace('.pdf', '')

        # 格式 4：地段 地號地號[編號].pdf（空格分隔，含"地號"文字）
        # 如：高雄市鳥松區華美段 1077-0026地號.pdf
        # 或：高雄市鳥松區華美段 1077-0026地號2-1.pdf
        pattern_space = r'(.+?)\s+(\d+-\d+)地號(.*)$'
        match = re.match(pattern_space, name)

        if match:
            地段 = match.group(1).strip()  # 高雄市鳥松區華美段 或 高雄市鳥松區2223華美段
            地號 = match.group(2)  # 1077-0026
            編號 = match.group(3)  # 空字串 或 2-1 或 2-2 或 3-1

            # 根據編號推斷區段類型
            if not 編號 or 編號.strip() == '':
                # 無編號 → 土地標示部
                區段類型 = "土地標示部"
            elif 編號.startswith('2-'):
                # 2-1, 2-2, 2-3 → 土地所有權部
                區段類型 = f"土地所有權部{編號}"
            elif 編號.startswith('3-'):
                # 3-1, 3-2 → 土地他項權利部
                區段類型 = f"土地他項權利部{編號}"
            else:
                # 未知編號，預設為所有權部
                區段類型 = f"土地所有權部{編號}"

            return (地段, 地號, 區段類型)

        # 正則匹配：地段-地號-區段類型
        # 優先匹配：地段-地號-序號-區段類型（如：翁公園段-3163-3-土地標示部）
        pattern_with_seq = r'(.+?)-(\d+)-(\d+)-(.+)'
        match = re.match(pattern_with_seq, name)

        if match:
            地段 = match.group(1)  # 高雄市苓雅區翁公園段
            地號 = match.group(2)  # 3163
            序號 = match.group(3)  # 3
            區段類型 = match.group(4)  # 土地標示部

            # 將序號合併到區段類型中（統一格式）
            # 3-土地標示部 → 土地標示部 (標示部不需要序號)
            # 2-土地所有權部 → 土地所有權部2-1 (轉換為標準格式)
            if "標示部" in 區段類型:
                # 標示部不需要序號
                pass
            elif "所有權部" in 區段類型:
                區段類型 = f"{區段類型}2-{序號}"
            elif "他項權利部" in 區段類型:
                區段類型 = f"{區段類型}3-{序號}"

            return (地段, 地號, 區段類型)

        # 標準格式：地段-地號-區段類型（如：自立段-963-土地所有權部）
        pattern = r'(.+?)-(\d+)-(.+)'
        match = re.match(pattern, name)

        if match:
            地段 = match.group(1)  # 高雄市鳥松區華美段
            地號 = match.group(2)  # 0777
            區段類型 = match.group(3)  # 土地標示部 或 土地所有權部2-1

            return (地段, 地號, 區段類型)

        return (None, None, None)

    def classify_section_type(self, section_name: str) -> Tuple[str, str, int]:
        """
        分類區段類型

        Args:
            section_name: 區段名稱（從檔名提取）

        Returns:
            (類別, 子類型, 記錄編號)

        範例：
        - "土地標示部" → ("土地", "標示部", 1)
        - "土地所有權部2-1" → ("土地", "所有權部", 1)
        - "土地所有權部2-2" → ("土地", "所有權部", 2)
        - "建物他項權利部3-1" → ("建物", "他項權利部", 1)
        """
        # 提取類別（土地/建物）
        if section_name.startswith("土地"):
            類別 = "土地"
            子類型_部分 = section_name[2:]  # 移除"土地"
        elif section_name.startswith("建物"):
            類別 = "建物"
            子類型_部分 = section_name[2:]  # 移除"建物"
        else:
            return ("unknown", "unknown", 0)

        # 提取子類型和記錄編號
        # 範例：標示部、所有權部2-1、他項權利部3-2

        if "標示部" in 子類型_部分:
            子類型 = "標示部"
            記錄編號 = 1  # 標示部只有一份
        elif "所有權部" in 子類型_部分:
            子類型 = "所有權部"
            # 提取記錄編號（如果有）
            match = re.search(r'所有權部(\d+)-(\d+)', 子類型_部分)
            if match:
                記錄編號 = int(match.group(2))  # 取 2-1 中的 1
            else:
                記錄編號 = 1  # 沒有編號就是第一筆
        elif "他項權利部" in 子類型_部分:
            子類型 = "他項權利部"
            # 提取記錄編號（如果有）
            match = re.search(r'他項權利部(\d+)-(\d+)', 子類型_部分)
            if match:
                記錄編號 = int(match.group(2))  # 取 3-1 中的 1
            else:
                記錄編號 = 1
        else:
            子類型 = "unknown"
            記錄編號 = 0

        return (類別, 子類型, 記錄編號)

    def group_files_by_lot_number(self, pdf_files: List[str], parser=None,
                                  progress_callback=None, abort_check=None) -> Dict[str, List[Tuple]]:
        """
        按地號/建號分組 PDF 檔案

        Args:
            pdf_files: PDF 檔案路徑清單
            parser: TelereportSimpleParser 實例（可選，用於從PDF內容提取資訊）

        Returns:
            {
                "高雄市鳥松區華美段-0777": [
                    (檔案路徑, 類別, 子類型, 記錄編號),
                    ...
                ],
                "高雄市鳳山區自由路192號-00168-000": [
                    (檔案路徑, 類別, 子類型, 記錄編號),
                    ...
                ],
                ...
            }

        Note:
            跳過的檔案會存放在 self.skipped_files 列表中，格式為：
            [{"filename": "xxx.pdf", "reason": "跳過原因"}, ...]
        """
        groups = defaultdict(list)
        self.skipped_files = []  # 記錄被跳過的檔案
        self.grouping_details = []  # 記錄分組詳情（用於 GUI 顯示）

        print(f"\n📂 開始分組 {len(pdf_files)} 個檔案...")

        total_files = len(pdf_files)
        for idx, pdf_path in enumerate(pdf_files, 1):
            # 中斷檢查（含暫停：abort_check 內部可阻塞等待「繼續」）
            if abort_check is not None and abort_check():
                print(f"⏹ 掃描已中斷（{idx-1}/{total_files}）")
                break
            # 進度回呼（讓 GUI 顯示掃描進度）
            if progress_callback is not None:
                progress_callback(idx, total_files, os.path.basename(pdf_path))
            filename = os.path.basename(pdf_path)

            地段 = ""
            地號 = ""
            建號 = ""
            建物門牌 = ""
            區段名稱 = ""
            is_building = False  # 是否為建物謄本

            # 優先從 PDF 內容提取地段地號/建號（確保使用實際資料）
            if parser:
                try:
                    # 從PDF內容提取資訊
                    result = parser.process_single_pdf(pdf_path)

                    if result.get("success"):
                        fields = result.get("fields", {})
                        section_type = result.get("section_type", "")

                        # 判斷是土地還是建物謄本
                        建號 = fields.get("建號", "")
                        建物門牌 = fields.get("建物門牌", "")
                        地號 = fields.get("地號", "")

                        # 如果有建號或建物門牌，視為建物謄本
                        if 建號 or 建物門牌:
                            is_building = True

                        # 提取地段資訊
                        縣市 = fields.get("縣市", "")
                        鄉鎮市區 = fields.get("鄉鎮市區", "")
                        地段_raw = fields.get("地段", "")

                        # 組合地段
                        if 縣市 and 鄉鎮市區:
                            地段 = f"{縣市}{鄉鎮市區}{地段_raw}".replace(" ", "")
                        else:
                            地段 = 地段_raw

                        # 使用section_type作為區段名稱
                        if is_building:
                            # 建物謄本
                            if section_type == "標示部":
                                區段名稱 = "建物標示部"
                            elif section_type == "所有權部":
                                區段名稱 = "建物所有權部"
                            elif section_type == "他項權利部":
                                區段名稱 = "建物他項權利部"
                            else:
                                區段名稱 = f"建物{section_type}"
                        else:
                            # 土地謄本
                            if section_type == "標示部":
                                區段名稱 = "土地標示部"
                            elif section_type == "所有權部":
                                區段名稱 = "土地所有權部"
                            elif section_type == "他項權利部":
                                區段名稱 = "土地他項權利部"
                            else:
                                區段名稱 = f"土地{section_type}"
                    elif result.get("skipped"):
                        # 檔案被跳過（如掃描圖片 PDF）
                        error_msg = result.get("error", "未知原因")
                        format_type = result.get("format_info", {}).get("format_type", "unknown")
                        print(f"⏭️  已跳過: {filename}")
                        print(f"    原因: {error_msg}")
                        self.skipped_files.append({
                            "filename": filename,
                            "file_path": pdf_path,
                            "reason": error_msg,
                            "format_type": format_type
                        })
                        continue  # 直接跳過此檔案

                except Exception as e:
                    print(f"⚠️  無法解析PDF內容: {filename} - {str(e)[:50]}")

            # 建物謄本：用建號或門牌作為分組依據
            if is_building:
                # 建物謄本用建號或門牌分組
                if 建號:
                    # 用地段+建號作為識別碼
                    lot_id = f"{地段}-{建號}" if 地段 else f"建號-{建號}"
                    print(f"  ℹ️  建物: 地段={地段[:20] if 地段 else '空'}, 建號={建號}, 區段={區段名稱}")
                elif 建物門牌:
                    # 用門牌作為識別碼（去除空格）
                    門牌_clean = 建物門牌.replace(" ", "").replace("\n", "")
                    lot_id = f"門牌-{門牌_clean}"
                    print(f"  ℹ️  建物(門牌): 門牌={門牌_clean[:30]}, 區段={區段名稱}")
                else:
                    print(f"⚠️  建物謄本無法提取建號或門牌: {filename}")
                    print(f"     提取結果: 地段={地段}, 地號={地號}, 建號={建號}, 建物門牌={建物門牌}")
                    self.skipped_files.append({
                        "filename": filename,
                        "file_path": pdf_path,
                        "reason": "建物謄本無法提取建號或門牌",
                        "format_type": "extraction_failed"
                    })
                    continue
            else:
                # 土地謄本：如果 PDF 內容提取失敗，才從檔名提取作為備選方案
                if not 地段 or not 地號:
                    print(f"  ℹ️  從檔名提取地段地號（PDF 內容提取失敗）: {filename}")
                    地段, 地號, 區段名稱 = self.extract_lot_number_from_filename(filename)

                if not 地段 or not 地號:
                    print(f"⚠️  無法解析檔案（地段或地號為空）: {filename}")
                    self.skipped_files.append({
                        "filename": filename,
                        "file_path": pdf_path,
                        "reason": f"無法提取地段地號 (地段={地段 or '空'}, 地號={地號 or '空'})",
                        "format_type": "extraction_failed"
                    })
                    continue

                # 建立地號識別碼
                lot_id = f"{地段}-{地號}"
                print(f"  ℹ️  土地: 地段={地段[:20] if 地段 else '空'}, 地號={地號}, 區段={區段名稱}")

            # 分類區段類型
            類別, 子類型, 記錄編號 = self.classify_section_type(區段名稱)

            if 類別 == "unknown":
                print(f"⚠️  無法識別區段類型: {區段名稱} ({filename})")
                self.skipped_files.append({
                    "filename": filename,
                    "file_path": pdf_path,
                    "reason": f"無法識別區段類型: {區段名稱}",
                    "format_type": "unknown_section"
                })
                continue

            # 加入分組
            groups[lot_id].append({
                "file_path": pdf_path,
                "filename": filename,
                "類別": 類別,
                "子類型": 子類型,
                "記錄編號": 記錄編號,
                "原始區段名稱": 區段名稱
            })

            # 記錄分組詳情
            self.grouping_details.append({
                "filename": filename,
                "lot_id": lot_id,
                "地段": 地段,
                "地號": 地號 if not is_building else "",
                "建號": 建號 if is_building else "",
                "類別": 類別,
                "子類型": 子類型
            })
            print(f"  [{idx}/{len(pdf_files)}] {filename[:40]}... → {lot_id}")

        # ============== 合併同一地段不同建號的建物分組 ==============
        # 某些建物的標示部和所有權部使用不同建號（例如 03442-000 和 03443-000）
        # 但實際上屬於同一棟建物。這裡將它們合併到標示部所在的分組。
        building_groups = {}  # 地段 -> [(lot_id, has_標示部, has_所有權部_or_他項)]
        for lot_id, files in groups.items():
            # 只處理建物分組
            if not any(f["類別"] == "建物" for f in files):
                continue
            # 提取地段（從 lot_id 中去掉建號部分）
            # lot_id 格式：「高雄市新興區新興段一小段-03443-000」
            parts = lot_id.rsplit("-", 2)
            if len(parts) >= 3:
                地段_key = parts[0]  # 地段部分
            else:
                continue

            has_標示部 = any(f["子類型"] == "標示部" for f in files)
            has_非標示部 = any(f["子類型"] in ("所有權部", "他項權利部") for f in files)

            if 地段_key not in building_groups:
                building_groups[地段_key] = []
            building_groups[地段_key].append((lot_id, has_標示部, has_非標示部))

        # 合併：如果同一地段有多個建號分組，將非標示部的分組合併到標示部的分組
        for 地段_key, group_infos in building_groups.items():
            if len(group_infos) <= 1:
                continue

            # 找到有標示部的分組
            標示部_groups = [g for g in group_infos if g[1]]  # has_標示部 == True
            非標示部_only_groups = [g for g in group_infos if not g[1] and g[2]]  # 只有所有權部/他項權利部

            if len(標示部_groups) == 1 and 非標示部_only_groups:
                target_lot_id = 標示部_groups[0][0]
                for source_lot_id, _, _ in 非標示部_only_groups:
                    print(f"  🔗 合併建物分組: {source_lot_id} → {target_lot_id}")
                    groups[target_lot_id].extend(groups[source_lot_id])
                    del groups[source_lot_id]

        # 排序每組的檔案（按類別、子類型、記錄編號）
        for lot_id in groups:
            groups[lot_id].sort(key=lambda x: (
                0 if x["類別"] == "土地" else (1 if x["類別"] == "建物" else 2),  # 土地優先，建物其次
                0 if x["子類型"] == "標示部" else (1 if x["子類型"] == "所有權部" else 2),  # 標示部 > 所有權部 > 他項權利部
                x["記錄編號"]  # 記錄編號升序
            ))

        # 輸出分組摘要
        print(f"\n📊 分組完成:")
        print(f"   總檔案數: {len(pdf_files)}")
        print(f"   成功分組: {len(self.grouping_details)}")
        print(f"   跳過檔案: {len(self.skipped_files)}")
        print(f"   分組數量: {len(groups)}")
        for lot_id, files in groups.items():
            print(f"   - {lot_id}: {len(files)} 個檔案")

        return dict(groups)

    def merge_lot_data(self, lot_files: List[Dict], parser) -> Dict:
        """
        合併同一地號的多個 PDF 資料

        Args:
            lot_files: 同一地號的檔案清單（已排序）
            parser: TelereportSimpleParser 實例

        Returns:
            合併後的完整資料
        """
        if not lot_files:
            return {}

        # 初始化合併結果
        merged = {
            "謄本類型": "土地建物謄本 - 電傳",
            "基本資訊": {
                "地號建號": "",
                "謄本格式": "電傳謄本",
                "查詢時間": ""
            },
            "土地標示部": {},
            "土地所有權部": [],
            "土地他項權利部": [],
            "建物標示部": {},
            "建物所有權部": [],
            "建物他項權利部": [],
            "處理資訊": {
                "來源檔案": []
            }
        }

        # 提取地號/建號識別（優先從 PDF 首行，備選從欄位）
        first_file = lot_files[0]

        # 先嘗試從 PDF 內容提取
        地段 = ""
        地號 = ""
        建號 = ""
        地號建號_display = ""
        is_building = first_file.get("類別") == "建物"

        try:
            result = parser.process_single_pdf(first_file["file_path"])
            if result.get("success"):
                fields = result.get("fields", {})
                縣市 = fields.get("縣市", "")
                鄉鎮市區 = fields.get("鄉鎮市區", "")
                地段_raw = fields.get("地段", "")  # 已經格式化（例如 "磚子段"）
                地號 = fields.get("地號", "")
                建號 = fields.get("建號", "")

                # 組合地段
                if 縣市 and 鄉鎮市區:
                    地段 = f"{縣市}{鄉鎮市區}{地段_raw}".replace(" ", "")
                else:
                    地段 = 地段_raw

                # 構建顯示格式
                if is_building and 建號:
                    地號建號_display = f"{地段} {建號}建號"
                elif 地號:
                    地號建號_display = f"{地段} {地號}地號"

        except Exception as e:
            print(f"  ⚠️  從 PDF 內容提取地段失敗: {str(e)[:50]}")

        # 如果 PDF 內容提取失敗，從檔名提取作為備選方案
        if not 地號建號_display:
            地段, 地號, _ = self.extract_lot_number_from_filename(first_file["filename"])
            地號建號_display = f"{地段} {地號}地號" if 地段 and 地號 else ""

        merged["基本資訊"]["地號建號"] = 地號建號_display

        # 逐個處理檔案
        print(f"\n🔄 開始合併 {len(lot_files)} 個檔案:")
        for idx, file_info in enumerate(lot_files, 1):
            pdf_path = file_info["file_path"]
            類別 = file_info["類別"]
            子類型 = file_info["子類型"]

            print(f"  [{idx}/{len(lot_files)}] 處理: {類別}{子類型} ({file_info['filename'][:40]}...)")

            try:
                # 使用 parser 處理單一 PDF
                result = parser.parse_single_file(pdf_path)

                # 檢查解析結果
                if not result:
                    print(f"    ⚠️ 解析結果為空")
                    continue
                if not result.get("標示部") and not result.get("所有權部") and not result.get("他項權利部"):
                    print(f"    ⚠️ 未提取到任何區段資料")
                else:
                    print(f"    ✓ 成功提取: 標示部={bool(result.get('標示部'))}, 所有權部={len(result.get('所有權部', []))}筆, 他項權利部={len(result.get('他項權利部', []))}筆")

                # 記錄來源檔案
                merged["處理資訊"]["來源檔案"].append(file_info["filename"])

                # 根據類別和子類型合併資料
                if 類別 == "土地":
                    if 子類型 == "標示部":
                        # 標示部：單一物件（覆蓋）
                        if result.get("標示部"):
                            merged["土地標示部"] = result["標示部"]
                            # 提取查詢時間到基本資訊
                            if "查詢時間" in result["標示部"]:
                                merged["基本資訊"]["查詢時間"] = result["標示部"]["查詢時間"]
                                # 從標示部移除查詢時間
                                del merged["土地標示部"]["查詢時間"]
                    elif 子類型 == "所有權部":
                        # 所有權部：陣列（追加）
                        if result.get("所有權部"):
                            merged["土地所有權部"].extend(result["所有權部"])
                    elif 子類型 == "他項權利部":
                        # 他項權利部：陣列（追加）
                        if result.get("他項權利部"):
                            # 過濾掉在標示部已有的重複欄位（縣市、鄉鎮市區、地號、地段）
                            filtered_records = []
                            for record in result["他項權利部"]:
                                filtered_record = {k: v for k, v in record.items()
                                                 if k not in ["縣市", "鄉鎮市區", "地號", "地段"]}
                                filtered_records.append(filtered_record)
                            merged["土地他項權利部"].extend(filtered_records)

                elif 類別 == "建物":
                    if 子類型 == "標示部":
                        if result.get("標示部"):
                            merged["建物標示部"] = result["標示部"]
                            # 提取查詢時間到基本資訊
                            if "查詢時間" in result["標示部"]:
                                merged["基本資訊"]["查詢時間"] = result["標示部"]["查詢時間"]
                                # 從標示部移除查詢時間
                                del merged["建物標示部"]["查詢時間"]
                    elif 子類型 == "所有權部":
                        if result.get("所有權部"):
                            merged["建物所有權部"].extend(result["所有權部"])
                    elif 子類型 == "他項權利部":
                        if result.get("他項權利部"):
                            # 過濾掉在標示部已有的重複欄位
                            filtered_records = []
                            for record in result["他項權利部"]:
                                filtered_record = {k: v for k, v in record.items()
                                                 if k not in ["縣市", "鄉鎮市區", "建號", "地段"]}
                                filtered_records.append(filtered_record)
                            merged["建物他項權利部"].extend(filtered_records)

            except Exception as e:
                print(f"    ⚠️  處理失敗: {str(e)[:50]}")
                continue

        # 判斷謄本類型（土地/建物/土地建物）
        has_land = bool(merged["土地標示部"] or merged["土地所有權部"])
        has_building = bool(merged["建物標示部"] or merged["建物所有權部"])

        if has_land and has_building:
            merged["謄本類型"] = "土地建物謄本 - 電傳"
        elif has_land:
            merged["謄本類型"] = "土地謄本 - 電傳"
        elif has_building:
            merged["謄本類型"] = "建物謄本 - 電傳"

        # 收集所有查詢時間，取最新的一個
        all_query_times = []

        # 清理所有權部中的輔助字段（這些只是用於合併，不應出現在最終輸出）
        for record in merged["土地所有權部"]:
            record.pop("地段", None)
            record.pop("縣市", None)
            record.pop("鄉鎮市區", None)

            # 收集查詢時間並從記錄中移除
            if "查詢時間" in record:
                all_query_times.append(record.pop("查詢時間"))

            # 清理自動發現欄位的標記
            keys_to_rename = [k for k in record.keys() if k.startswith("📌")]
            for old_key in keys_to_rename:
                new_key = old_key.replace("📌", "")
                record[new_key] = record.pop(old_key)

        for record in merged["建物所有權部"]:
            record.pop("地段", None)
            record.pop("縣市", None)
            record.pop("鄉鎮市區", None)

            # 收集查詢時間並從記錄中移除
            if "查詢時間" in record:
                all_query_times.append(record.pop("查詢時間"))

            # 清理自動發現欄位的標記
            keys_to_rename = [k for k in record.keys() if k.startswith("📌")]
            for old_key in keys_to_rename:
                new_key = old_key.replace("📌", "")
                record[new_key] = record.pop(old_key)

        # 清理標示部和他項權利部的標記
        for section in ["土地標示部", "建物標示部"]:
            if isinstance(merged[section], dict):
                keys_to_rename = [k for k in merged[section].keys() if k.startswith("📌")]
                for old_key in keys_to_rename:
                    new_key = old_key.replace("📌", "")
                    merged[section][new_key] = merged[section].pop(old_key)

        for section in ["土地他項權利部", "建物他項權利部"]:
            for record in merged[section]:
                # 收集查詢時間並從記錄中移除
                if "查詢時間" in record:
                    all_query_times.append(record.pop("查詢時間"))

                keys_to_rename = [k for k in record.keys() if k.startswith("📌")]
                for old_key in keys_to_rename:
                    new_key = old_key.replace("📌", "")
                    record[new_key] = record.pop(old_key)

        # 更新基本資訊中的查詢時間為最新的一個
        if all_query_times:
            # 取最新的查詢時間（假設格式為 "民國XXX年XX月XX日 HH:MM"）
            # 按字串排序，最後一個是最新的
            merged["基本資訊"]["查詢時間"] = max(all_query_times)

        return merged


# 測試用主程式
if __name__ == "__main__":
    print("電傳謄本多檔案合併器 - 測試")
    print("=" * 60)

    # 測試檔名解析
    merger = TelereportFileMerger()

    test_filenames = [
        "高雄市鳥松區華美段-0777-土地標示部.pdf",
        "高雄市鳥松區華美段-0777-土地所有權部2-1.pdf",
        "高雄市鳥松區華美段-0777-土地所有權部2-2.pdf",
        "高雄市鳥松區華美段-0777-土地他項權利部3-1.pdf",
        "臺中市大雅區自立段-963-土地所有權部.pdf",
    ]

    for filename in test_filenames:
        地段, 地號, 區段 = merger.extract_lot_number_from_filename(filename)
        類別, 子類型, 編號 = merger.classify_section_type(區段)
        print(f"{filename}")
        print(f"  → 地段={地段}, 地號={地號}")
        print(f"  → 類別={類別}, 子類型={子類型}, 編號={編號}")
        print()
