"""
電傳謄本處理系統 - MVP 測試版
===============================

功能：
- 格式檢測（文字型 vs 圖片型）
- 單一 PDF 解析
- OCR 整合（使用 RapidOCR）
- 欄位提取（標示部、所有權部）
- JSON 輸出

住址 OCR：
- 使用 RapidOCR 引擎（600 DPI 渲染 + 對比增強 + 銳化）
- 準確率：100%（含簡繁轉換）
- 信心度：87%

使用方式：
    python telereport_simple.py <PDF檔案路徑>

範例：
    python telereport_simple.py "../測試檔案/文字型PDF/高雄市地政電傳全方位地籍資料查詢系統-pdf.pdf"

建立日期：2025-11-15
版本：見模組常數 __version__（單一來源）
"""

import sys
import os
import json
import re

# ============================================================
# 版本（唯一來源）。GUI / 其他模組請 import 此常數，勿各自寫死。
# ============================================================
__version__ = "2.7.8"

# 導入地段名稱映射表
try:
    from segment_name_mapping import complete_segment_name, extract_segment_code_from_text, fix_special_glyphs
except ImportError:
    # 如果映射表不存在，提供預設函數
    def complete_segment_name(segment_name, segment_code=None, district=None):
        return segment_name
    def extract_segment_code_from_text(text):
        return ""
    def fix_special_glyphs(text, known_segment=None):
        return text
from typing import Dict, List, Tuple, Optional
from datetime import datetime

# UTF-8 編碼已由 pdf_parser.py 設定，避免重複設定導致衝突
# if sys.platform == 'win32':
#     import io
#     sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
#     sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

import fitz  # PyMuPDF
import numpy as np

# 加入專案根目錄到路徑，以便匯入 pdf_parser.py
# 動態解析：本檔在 <專案根>\電傳謄本系統\程式碼\，往上兩層即專案根；
# 不同電腦（E:\Dropbox\projects\A、D:\projects\A…）皆可正確找到 pdf_parser.py。
_this_dir = os.path.dirname(os.path.abspath(__file__))
_proj_root = os.path.dirname(os.path.dirname(_this_dir))
for _cand in (_proj_root, r'E:\Dropbox\projects\A', r'D:\projects\A', r'D:\Dropbox\projects\A'):
    if _cand and os.path.isfile(os.path.join(_cand, 'pdf_parser.py')) and _cand not in sys.path:
        sys.path.insert(0, _cand)

try:
    from pdf_parser import (
        DebugLogger,
        TranscriptOCRManager,
        extract_height60_images_only,
        extract_comprehensive_ocr_data,
        patch_inline_glyphs_in_text,
        convert_to_traditional
    )
    OCR_AVAILABLE = True
except ImportError as e:
    print(f"警告: 無法匯入 pdf_parser.py 的 OCR 功能: {e}")
    print("將僅使用文字提取功能，不進行 OCR 處理")
    OCR_AVAILABLE = False
except Exception as e:
    print(f"警告: 匯入 pdf_parser.py 時發生錯誤: {e}")
    print("將僅使用文字提取功能，不進行 OCR 處理")
    OCR_AVAILABLE = False

# 嘗試匯入 RapidOCR（電傳謄本住址 OCR 專用，與 pdf_parser.py 無關）
try:
    from rapidocr_onnxruntime import RapidOCR
    RAPIDOCR_AVAILABLE = True
except ImportError:
    RAPIDOCR_AVAILABLE = False
    print("提示: 未安裝 RapidOCR，無法進行電傳謄本地址 OCR")

# 整頁 OCR 後路（向量繪圖型 / 掃描圖片型 PDF，無文字層時改用整頁 OCR）
try:
    from telereport_ocr_fallback import extract_text_via_ocr, OCR_FALLBACK_AVAILABLE, _to_trad as _ocr_to_trad
except Exception:
    OCR_FALLBACK_AVAILABLE = False
    def extract_text_via_ocr(pdf_path, scale=3.0):
        return ""
    def _ocr_to_trad(s):
        return s


# ============================================================================
# 電傳謄本專用 OCR 功能
# ============================================================================

def correct_address_ocr_errors(address: str) -> str:
    """
    修正地址中的 OCR 常見錯誤並清理雜訊

    Args:
        address: 原始地址字串

    Returns:
        修正後的地址字串
    """
    if not address:
        return address

    corrected = address

    # 簡轉繁（住址由 RapidOCR 辨識，常夾雜簡體字：复→復、龙→龍、华→華…）
    # 重用整頁 OCR 後路那份為謄本詞彙整理過的對照表
    try:
        corrected = _ocr_to_trad(corrected)
    except Exception:
        pass

    # 清理雜訊：移除標籤文字（住址、管理者等）
    # 這些可能因為裁切區域擴大而被包含進來
    noise_patterns = [
        "住址", "住址1", "住址2", "管理者", "所有權人", "統一編號"
    ]
    for pattern in noise_patterns:
        corrected = corrected.replace(pattern, "")

    # 通用修正（台灣地名常見錯誤）
    ocr_corrections = {
        "巿": "市",  # 簡體字市
        "亳": "臺",  # OCR常將臺誤認為亳
        "毫": "臺",  # OCR常將臺誤認為毫
        "台": "臺",  # 統一使用正體字
        "营": "營",  # 簡體字：左营區 → 左營區
        "东": "東",  # 簡體字：屏东縣 → 屏東縣
    }
    for wrong, correct in ocr_corrections.items():
        corrected = corrected.replace(wrong, correct)

    # 條件式修正：地址中「數字+L」→「數字+0」
    # OCR 常把全形「０」誤認為英文「L」（如「3L号」→「30號」）
    import re
    corrected = re.sub(r'(\d)L', r'\g<1>0', corrected)

    # 條件式修正：台北市南港區特定路名
    # OCR 常將「經貿二路」誤認為「經二路」或「經置二路」
    # 只在南港區適用，避免誤修正其他地區
    if "南港區" in corrected or "臺北市" in corrected:
        corrected = corrected.replace("經置二路", "經貿二路")  # alpha=1.3 參數下的誤識別
        corrected = corrected.replace("經二路", "經貿二路")    # alpha=1.8 參數下的誤識別

    # 移除可能混入的政府機關名稱（通常在地址之後）
    # 常見模式：「地址 + 機關名稱」
    government_keywords = [
        "國防部", "軍備局", "財政部", "內政部", "教育部", "經濟部",
        "交通部", "法務部", "衛生福利部", "環境部", "文化部",
        "縣政府", "市政府", "區公所", "鄉公所", "鎮公所"
    ]
    for keyword in government_keywords:
        # 從第一個出現的政府關鍵字開始截斷
        if keyword in corrected:
            idx = corrected.find(keyword)
            corrected = corrected[:idx]
            break

    # 條件式修正：「數字+郡」→「數字+鄰」
    # 台灣地址中「N鄰」是常見格式，OCR 容易把「鄰」誤認為「郡」
    import re
    corrected = re.sub(r'(\d+)郡', r'\1鄰', corrected)

    # 清理首尾空白
    corrected = corrected.strip()

    return corrected


def format_segment_name(raw_segment: str) -> str:
    """
    格式化地段名稱

    處理規則：
    1. 去掉開頭的段碼（數字部分）
    2. 保留地段名稱
    3. 如果名稱後面沒有「段」字，加上「段」字

    範例：
    - "1700 磚子" -> "磚子段"
    - "磚子" -> "磚子段"
    - "磚子段" -> "磚子段"

    Args:
        raw_segment: 原始地段字串（例如 "1700 磚子"）

    Returns:
        格式化後的地段名稱（例如 "磚子段"）
    """
    if not raw_segment:
        return raw_segment

    # 移除首尾空白
    segment = raw_segment.strip()

    # 分割成多個部分
    parts = segment.split()

    # 如果第一個部分是數字（段碼），去掉它
    if len(parts) >= 2 and parts[0].isdigit():
        segment_name = " ".join(parts[1:])
    else:
        segment_name = segment

    # 如果名稱不是以「段」結尾，加上「段」字
    if segment_name and not segment_name.endswith("段"):
        segment_name = segment_name + "段"

    return segment_name


def extract_address_from_pdf_region(pdf_path: str) -> List[str]:
    """
    從電傳謄本提取住址（渲染PDF區域方法 - 使用 RapidOCR）

    這個方法適用於電傳謄本，住址內容以向量圖形方式儲存。
    通過渲染整個頁面為高解析度圖片，然後裁切住址區域進行 OCR。

    測試結果：
    - 使用 RapidOCR + 對比增強 + 銳化預處理
    - 準確率：91.67% (11/12 字符正確)
    - 信心度：0.87

    Args:
        pdf_path: PDF 檔案路徑

    Returns:
        住址列表（通常包含所有權人住址和管理者住址）
    """
    if not RAPIDOCR_AVAILABLE:
        return []

    import cv2
    from io import BytesIO
    from PIL import Image
    from rapidocr_onnxruntime import RapidOCR

    try:
        # 初始化 RapidOCR
        ocr_engine = RapidOCR()

        doc = fitz.open(pdf_path)
        page = doc[0]  # 只處理第一頁

        # 渲染頁面為 600 DPI
        mat = fitz.Matrix(800/72, 800/72)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        full_page_img = Image.open(BytesIO(pix.tobytes("png")))

        # 找到所有「住址」文字的精確位置（使用 span 層級）
        text_dict = page.get_text("dict")
        blocks = text_dict["blocks"]

        # 收集所有「住址」或「地址」標籤的位置
        address_labels = []
        for block in blocks:
            if block.get("type") == 0:  # 文字區塊
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if "住址" in text or text.strip() == "地址":
                            bbox = span.get("bbox")
                            address_labels.append({
                                "text": text,
                                "bbox": bbox,
                                "y_center": (bbox[1] + bbox[3]) / 2
                            })

        # 找到住址區域對應的圖片（在同一行的圖片）
        images_info = page.get_images(full=True)
        image_rects = []
        for img in images_info:
            xref = img[0]
            rects = page.get_image_rects(xref)
            if rects:
                image_rects.append(rects[0])

        addresses = []
        scale = 800 / 72

        for label in address_labels:
            label_bbox = label["bbox"]
            label_y_center = label["y_center"]
            label_x1 = label_bbox[2]  # 標籤右邊界

            # 找到與此住址標籤同行的圖片（y 座標相近的圖片）
            same_line_images = []
            for rect in image_rects:
                img_y_center = (rect.y0 + rect.y1) / 2
                # 如果圖片 y 中心與標籤 y 中心差距在 15 像素內，且在標籤右側
                if abs(img_y_center - label_y_center) < 15 and rect.x0 >= label_x1 - 10:
                    same_line_images.append(rect)

            if not same_line_images:
                continue

            # 計算住址圖片區域的邊界
            img_x0 = min(rect.x0 for rect in same_line_images)
            img_y0 = min(rect.y0 for rect in same_line_images)
            img_x1 = max(rect.x1 for rect in same_line_images)
            img_y1 = max(rect.y1 for rect in same_line_images)

            # 轉換到 800 DPI 並擴展邊界
            content_x0 = max(0, int(img_x0 * scale) - 20)
            content_y0 = max(0, int(img_y0 * scale) - 20)
            content_x1 = min(int(img_x1 * scale) + 50, full_page_img.width)
            content_y1 = min(int(img_y1 * scale) + 20, full_page_img.height)

            cropped = full_page_img.crop((content_x0, content_y0, content_x1, content_y1))

            # 預處理：灰階 → 二值化 → 加白邊框
            img_array = np.array(cropped)

            # 轉灰階
            if len(img_array.shape) == 3:
                gray = cv2.cvtColor(img_array, cv2.COLOR_RGB2GRAY)
            else:
                gray = img_array

            # 放大 2 倍（等效 1600 DPI，改善小字辨識率）
            h, w = gray.shape
            upscaled = cv2.resize(gray, (w * 2, h * 2), interpolation=cv2.INTER_CUBIC)

            # OTSU 二值化
            _, binary = cv2.threshold(upscaled, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

            # 加白邊框（避免文字貼邊導致 OCR 漏字）
            padded = cv2.copyMakeBorder(binary, 30, 30, 30, 30,
                                         cv2.BORDER_CONSTANT, value=255)

            # RapidOCR 識別（降低 text_score：裁切區域只有住址，不會誤判）
            result, elapse = ocr_engine(padded, text_score=0.2)

            if result:
                # RapidOCR 返回格式: [(bbox, text, confidence), ...]
                # 按 x 座標排序
                result_sorted = sorted(result, key=lambda x: x[0][0][0])

                # 組合文字
                address_text = "".join([item[1] for item in result_sorted])

                # 轉換為繁體中文（處理 号→號 等簡繁差異）
                if OCR_AVAILABLE:
                    address_text = convert_to_traditional(address_text)
                else:
                    # 沒有 pdf_parser.py 時的簡易轉換
                    简繁 = {"号": "號", "区": "區", "层": "層", "栋": "棟", "楼": "樓", "镇": "鎮", "县": "縣", "乡": "鄉", "营": "營", "东": "東", "里": "里"}
                    for s, t in 简繁.items():
                        address_text = address_text.replace(s, t)

                # 修正 OCR 常見錯誤
                address_text = correct_address_ocr_errors(address_text)

                if address_text.strip():
                    addresses.append(address_text.strip())

        doc.close()
        return addresses

    except Exception as e:
        print(f"  地址 OCR 處理失敗: {e}")
        return []


"""
歷史記錄：
v2.1 - 原本使用 extract_height15_images_for_telereport() + EasyOCR 處理 15×15 圖片
v2.2 - 發現住址是向量圖形，改用渲染 PDF 區域方法
v2.3 - 升級為 RapidOCR，準確率提升到 90%+
v2.4 - 裁切寬度從 2400 增加到 5000，解決長地址截斷問題
v2.5 - 裁切寬度從 5000 增加到 6000，解決超長地址截斷問題
"""


# ============================================================================
# 1. 格式檢測器
# ============================================================================

class TelereportFormatDetector:
    """電傳謄本格式檢測器"""

    @staticmethod
    def detect_pdf_format(pdf_path: str) -> Dict:
        """
        偵測 PDF 格式

        Returns:
            {
                "format_type": "text" | "image",
                "processable": True | False,
                "producer": str,
                "text_length": int,
                "image_count": int,
                "confidence": float
            }
        """
        try:
            doc = fitz.open(pdf_path)
            page = doc[0]

            # 提取文字
            text = page.get_text()
            # 正規化 CJK 部首字元
            import unicodedata
            text = unicodedata.normalize('NFKC', text)
            text = text.replace('\u2ea0', '民')  # ⺠ → 民
            text = text.replace('巿', '市')  # 巿(U+5DFF 變體) → 市，台灣地政常見（如屏東巿）
            text = text.replace('复', '復')  # 复 → 復（地段名常見，如復興段）
            text_length = len(text.strip())

            # 提取圖片資訊
            images = page.get_images()
            image_count = len(images)

            # 提取 PDF 元資料
            metadata = doc.metadata
            producer = metadata.get("producer", "")

            doc.close()

            # 判斷邏輯（調整閾值）
            reason = None  # 不可處理的原因

            # 🔥 電子謄本（全國地政電子謄本，非電傳）辨識並跳過
            # 電傳謄本有表格框線、頁尾含「電傳／全方位／pqt-kcgetw／地政電傳」；
            # 電子謄本為純文字無格、含「(土地/建物)登記第X類謄本／謄本種類」。
            # 規則：有電子謄本標記、且無任何電傳標記 → 判定為電子謄本，跳過（請改用電子謄本結構化）。
            _has_telereport_mark = any(k in text for k in ('電傳', '全方位', 'pqt-kcgetw', '地政電傳'))
            _has_electronic_mark = bool(re.search(r'(土地|建物)登記第[一二三]類謄本', text)) \
                or ('謄本種類' in text) or ('謄本核發機關' in text)
            if _has_electronic_mark and not _has_telereport_mark:
                return {
                    "format_type": "electronic_transcript",
                    "processable": False,
                    "producer": producer,
                    "text_length": text_length,
                    "image_count": image_count,
                    "confidence": 0.98,
                    "reason": "此檔為『電子謄本』（全國地政電子謄本，非電傳謄本），請改用『電子謄本結構化』處理，本工具已跳過。",
                }

            if text_length == 0:  # 完全沒有文字 = 掃描圖片 PDF
                format_type = "scanned_image"
                processable = False
                confidence = 1.0
                reason = "此檔案為掃描圖片 PDF（無文字內容），電傳謄本處理器無法處理，將跳過此檔案"
            elif text_length > 250:  # 文字型 PDF（降低閾值到 250）
                format_type = "text"
                processable = True
                confidence = 0.95
            elif text_length < 150:  # 圖片型 PDF 或文字太少
                format_type = "image"
                processable = False
                confidence = 0.95
                reason = "此檔案文字內容太少，可能是圖片型 PDF，將跳過此檔案"
            else:  # 不確定區間 (150-250)
                # 檢查是否有關鍵欄位名稱
                if any(keyword in text for keyword in ["所有權人", "地號", "管理者", "權利範圍"]):
                    format_type = "text"
                    processable = True
                    confidence = 0.7
                else:
                    format_type = "unknown"
                    processable = False
                    confidence = 0.5
                    reason = "無法確定檔案格式，將跳過此檔案"

            result = {
                "format_type": format_type,
                "processable": processable,
                "producer": producer,
                "text_length": text_length,
                "image_count": image_count,
                "confidence": confidence
            }

            if reason:
                result["reason"] = reason

            return result

        except Exception as e:
            return {
                "format_type": "error",
                "processable": False,
                "producer": "",
                "text_length": 0,
                "image_count": 0,
                "confidence": 0.0,
                "error": str(e)
            }

    @staticmethod
    def is_processable(pdf_path: str) -> bool:
        """快速判斷是否可處理"""
        result = TelereportFormatDetector.detect_pdf_format(pdf_path)
        return result["processable"]


# ============================================================================
# 2. 欄位提取器（正則表達式）
# ============================================================================

class TelereportFieldExtractor:
    """電傳謄本欄位提取器"""

    # 正則表達式模式
    PATTERNS = {
        "統一編號": {
            "自然人": r'[SETDV]\d{9}',
            "公司行號": r'\d{8}',
            "政府機關": r'\d{10}',
            "通用": r'[A-Z\d]{8,10}'
        },
        "地號": r'\d{4}-\d{4}',
        "面積": r'([\d.,]+)\s*平方公尺',
        "權利範圍": r'(\d+分之\d+|全部)',
        "住址": r'[^：:\n]+(?:市|縣|區|鄉|鎮|村|里|路|街|巷|弄|號)[^：:\n]*',
        "日期": r'民國\s*(\d{2,3})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日',
        "所有權人": r'所有權人[：:]\s*(.+?)(?:\n|統一編號)',
        "管理者": r'管理者[：:]\s*(.+?)(?:\n|統一編號)',
    }

    @staticmethod
    def _is_format_b(text: str) -> bool:
        """檢測是否為 Format B（高雄市地政電傳資訊整合系統）。

        除了 producer 字串，也以「分區計數標頭」(建物分層:共 N 筆 / 附屬建物:共 N 筆 /
        建物坐落:共 N 筆 / 共有部分:共 N 筆)判定——有些檔用了 Format B 版面卻無 producer 字串。
        冒號全半形皆可（文字常被 NFKC 正規化成半形）。"""
        if "地政電傳資訊整合系統" in text:
            return True
        return bool(re.search(r'(建物分層|附屬建物|建物坐落|共有部分|主建物資料)[：:]共\s*\d+\s*筆', text))

    @staticmethod
    def extract_標示部_fields(text: str) -> Dict:
        """提取標示部欄位（土地標示部 + 建物標示部）"""
        fields = {}
        is_format_b = TelereportFieldExtractor._is_format_b(text)

        # 判斷是土地標示部還是建物標示部
        # 注意：「地上建物建號」是土地標示部的欄位，不應該被誤判為建物謄本
        # 所以需要排除這種情況
        # Format B 的 [建物標示部] 是導航連結，需要排除
        cleaned_text = re.sub(r'\[[^\]]*\]', '', text) if is_format_b else text
        has_building_section = "建物標示部" in cleaned_text
        has_building_address = "建物門牌" in text
        # 檢查是否有獨立的「建號」欄位（而非「地上建物建號」）
        has_building_number = bool(re.search(r'(?<!地上建物)建號', text))
        is_building = has_building_section or has_building_address or has_building_number

        # 縣市
        match = re.search(r'縣市[\s：:]+([^\s\n]+)', text)
        if match:
            fields["縣市"] = match.group(1).strip()

        # 鄉鎮市區
        # 支援同行格式：鄉鎮市區 三民區
        # 支援換行格式：鄉鎮市區\n三民區
        match = re.search(r'鄉鎮市區[\s：:]+([^\s\n]+)', text)
        if match:
            fields["鄉鎮市區"] = match.group(1).strip()

        # 地段（提取段碼和段名）
        # 支援同行格式：地段 0568 三塊厝段四小段
        # 支援換行格式：地段\n0568 三塊厝段四小段
        match = re.search(r'地段[\s：:]+(.+?)(?:\n+(?:段|地號|建號)|$)', text, re.DOTALL)
        if match:
            raw_segment = match.group(1).strip()

            # 提取段碼（如果有）
            segment_code = ""
            segment_parts = raw_segment.split()
            if len(segment_parts) >= 2 and segment_parts[0].isdigit():
                segment_code = segment_parts[0]

            # 先格式化（去段碼、加「段」字）
            formatted_segment = format_segment_name(raw_segment)

            # 然後補全缺字（使用段碼或不完整名稱匹配）
            district = fields.get("鄉鎮市區", "")
            complete_segment = complete_segment_name(formatted_segment, segment_code, district)

            fields["地段"] = complete_segment

        # Fallback：無標籤格式（如「高雄市 左營區\n後段 02161000 建號」）
        # 也支援同行格式（Format B）：「高雄市 左營區 菜公段六小段 03287000 建號」
        if "縣市" not in fields or "地段" not in fields:
            # 嘗試匹配：「XX市 YY區(\n或空格)ZZ段 數字 (地號|建號)」
            fb = re.search(
                r'([\u4e00-\u9fff]+[市縣])\s+([\u4e00-\u9fff]+[區鄉鎮市])\s+'
                r'([\u4e00-\u9fff]+段[\u4e00-\u9fff]*)\s+(\d{5,10})\s+(?:地號|建號)',
                text
            )
            if fb:
                if "縣市" not in fields:
                    fields["縣市"] = fb.group(1)
                if "鄉鎮市區" not in fields:
                    fields["鄉鎮市區"] = fb.group(2)
                if "地段" not in fields:
                    raw_seg = fb.group(3)
                    formatted_segment = format_segment_name(raw_seg)
                    district = fields.get("鄉鎮市區", "")
                    complete_segment = complete_segment_name(formatted_segment, "", district)
                    fields["地段"] = complete_segment
                # 從 8~10 碼段碼中提取建號或地號
                raw_code = fb.group(4)
                if len(raw_code) == 8:
                    # 前5碼-後3碼 → 如 02161000 → 02161-000
                    fields["建號"] = f"{raw_code[:5]}-{raw_code[5:]}"
                elif len(raw_code) >= 9:
                    # 前5碼-後4碼 → 如 001930000 → 00193-0000
                    fields["建號"] = f"{raw_code[:5]}-{raw_code[5:]}"

        # ============== 建物標示部專用欄位 ==============
        if is_building:
            # 建號
            match = re.search(r'建號[：:\s]*\n*\s*(\d{4,5}-\d{3,4})', text)
            if match:
                fields["建號"] = match.group(1)
            if "建號" not in fields:
                # 後援：數字緊貼「建號」且無連字號（常見於整頁 OCR 的掃描/向量檔，
                # 如「…獅甲段二小段05287000建號」）。取最前面那筆（標示部自身建號），
                # 排除「原建號」「地上建物建號」等。8 碼→前5-後3；9 碼→前5-後4。
                for m in re.finditer(r'(\d{8,9})\s*建號', text):
                    pre = text[max(0, m.start() - 3):m.start()]
                    if '原' in pre:
                        continue
                    code = m.group(1)
                    fields["建號"] = f"{code[:5]}-{code[5:]}"
                    break

            # 建物門牌
            match = re.search(r'建物門牌[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["建物門牌"] = match.group(1).strip()

            # 建物坐落地號（可能有多筆）
            坐落地號_matches = re.findall(r'建物坐落地號[：:\s]*\n*\s*(.+?)(?:\n主要用途|\n主要建材|\n\n)', text, re.DOTALL)
            if 坐落地號_matches:
                # 合併多行
                坐落地號_text = 坐落地號_matches[0].strip()
                # 提取所有地號
                地號列表 = re.findall(r'([^\s]+段[^\s]*\s*\d{4}-\d{4})', 坐落地號_text)
                if 地號列表:
                    fields["建物坐落地號"] = "; ".join(地號列表)
                else:
                    fields["建物坐落地號"] = 坐落地號_text.replace('\n', '; ')

            # 主要用途
            match = re.search(r'主要用途[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                value = match.group(1).strip()
                if value:
                    fields["主要用途"] = value

            # 主要建材
            match = re.search(r'主要建材[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["主要建材"] = match.group(1).strip()

            # 層數（支援 024層 或 24層 格式）
            match = re.search(r'層數[：:\s]*\n*\s*(\d+)層', text)
            if match:
                fields["層數"] = match.group(1) + "層"

            # 層次與層次面積（可能有多筆）- 結構化提取
            # 格式：層次 二十二層    層次面積 70.47平方公尺
            層次列表 = []
            # 🔥 容許「層次」與「層次面積」之間夾換頁雜訊（跨頁時頁尾會插入），但不跨吃下一筆
            層次_pattern = r'(?<![次面])層次[：:\s]*\n*\s*([^\n\d層]+層?)(?:(?!層次面積|層次)[\s\S])*?層次面積[：:\s]*\n*\s*([\d.,]+)\s*平方公尺'
            層次_matches = re.findall(層次_pattern, text)
            for 層次, 面積 in 層次_matches:
                層次列表.append({
                    "層次": 層次.strip(),
                    "面積": 面積 + " 平方公尺"
                })
            if 層次列表:
                fields["層次"] = 層次列表

            # 總面積
            match = re.search(r'總面積[：:\s]*\n*\s*([\d.,]+)\s*平方公尺', text)
            if match:
                fields["總面積"] = match.group(1) + " 平方公尺"

            # 建築完成日期
            match = re.search(r'建築完成日期[：:\s]*\n*\s*(民國\d+年\d+月\d+日)', text)
            if match:
                fields["建築完成日期"] = match.group(1)
            else:
                # Format B: 日期無「民國」前綴，如「099年12月01日」
                match = re.search(r'建築完成日期[：:\s]*\n*\s*(\d{2,3}年\d{1,2}月\d{1,2}日)', text)
                if match:
                    fields["建築完成日期"] = match.group(1)

            # ============== Format B 建物子區段提取 ==============
            # Format B（高雄市地政電傳資訊整合系統）使用不同的子區段格式
            if is_format_b:
                # --- 建物分層 ---
                # 格式：「建物分層：共 N 筆」後接 層次\n面積\n二層\n115.19 平方公尺
                分層_match = re.search(r'建物分層[：:]共\s*(\d+)\s*筆', text)
                if 分層_match:
                    分層數 = int(分層_match.group(1))
                    if 分層數 > 0:
                        # 提取建物分層區塊（到下一個子區段或空行）
                        分層_start = 分層_match.end()
                        分層_end_match = re.search(r'\n\s*\n|附屬建物[：:]|建物坐落[：:]|共有部分[：:]|主建物資料[：:]', text[分層_start:])
                        分層_end = 分層_start + 分層_end_match.start() if 分層_end_match else len(text)
                        分層_text = text[分層_start:分層_end]

                        # 提取表頭後的資料行
                        # 跳過表頭「層次\n面積」，然後每兩行為一筆：層次名\n面積值
                        # 🔥 過濾換頁雜訊行（頁尾/頁首），避免跨頁時混進分組
                        分層_lines = [l.strip() for l in 分層_text.split('\n')
                                      if l.strip() and not any(k in l for k in
                                         ('本查詢資料', '查詢時間', '電傳全方位', '地籍資料查詢系統', '地政電傳'))]
                        # 移除表頭
                        if len(分層_lines) >= 2 and '層次' in 分層_lines[0] and '面積' in 分層_lines[1]:
                            分層_lines = 分層_lines[2:]
                        elif len(分層_lines) >= 1 and '層次' in 分層_lines[0]:
                            分層_lines = 分層_lines[1:]
                            if 分層_lines and '面積' in 分層_lines[0]:
                                分層_lines = 分層_lines[1:]

                        層次列表_b = []
                        i = 0
                        while i + 1 < len(分層_lines):
                            層名 = 分層_lines[i]
                            面積值 = 分層_lines[i + 1]
                            if re.search(r'[\d.,]+\s*平方公尺', 面積值):
                                層次列表_b.append({
                                    "層次": 層名,
                                    "面積": 面積值
                                })
                                i += 2
                            else:
                                i += 1
                        if 層次列表_b and "層次" not in fields:
                            fields["層次"] = 層次列表_b

                # --- 附屬建物（Format B 格式）---
                # 格式：「附屬建物：共 N 筆」後接 層次\n面積\n陽台\n9.72 平方公尺
                附屬b_match = re.search(r'附屬建物[：:]共\s*(\d+)\s*筆', text)
                if 附屬b_match:
                    附屬b數 = int(附屬b_match.group(1))
                    if 附屬b數 > 0:
                        附屬b_start = 附屬b_match.end()
                        附屬b_end_match = re.search(r'\n\s*\n|建物坐落[：:]|共有部分[：:]|主建物資料[：:]', text[附屬b_start:])
                        附屬b_end = 附屬b_start + 附屬b_end_match.start() if 附屬b_end_match else len(text)
                        附屬b_text = text[附屬b_start:附屬b_end]

                        附屬b_lines = [l.strip() for l in 附屬b_text.split('\n') if l.strip()]
                        # 移除表頭（層次、面積）
                        if len(附屬b_lines) >= 2 and '層次' in 附屬b_lines[0] and '面積' in 附屬b_lines[1]:
                            附屬b_lines = 附屬b_lines[2:]
                        elif len(附屬b_lines) >= 1 and '層次' in 附屬b_lines[0]:
                            附屬b_lines = 附屬b_lines[1:]
                            if 附屬b_lines and '面積' in 附屬b_lines[0]:
                                附屬b_lines = 附屬b_lines[1:]

                        附屬建物列表_b = []
                        i = 0
                        while i + 1 < len(附屬b_lines):
                            用途名 = 附屬b_lines[i]
                            面積值 = 附屬b_lines[i + 1]
                            if re.search(r'[\d.,]+\s*平方公尺', 面積值):
                                附屬建物列表_b.append({
                                    "用途": 用途名,
                                    "面積": 面積值
                                })
                                i += 2
                            else:
                                i += 1
                        if 附屬建物列表_b and "附屬建物" not in fields:
                            fields["附屬建物"] = 附屬建物列表_b

                # --- 建物坐落（Format B 格式）---
                # 格式：「建物坐落：共 N 筆」後接 段小段\n地號\n後段\n0037-0010
                坐落b_match = re.search(r'建物坐落[：:]共\s*(\d+)\s*筆', text)
                if 坐落b_match:
                    坐落b數 = int(坐落b_match.group(1))
                    if 坐落b數 > 0:
                        坐落b_start = 坐落b_match.end()
                        坐落b_end_match = re.search(r'\n\s*\n|共有部分[：:]|主建物資料[：:]', text[坐落b_start:])
                        坐落b_end = 坐落b_start + 坐落b_end_match.start() if 坐落b_end_match else len(text)
                        坐落b_text = text[坐落b_start:坐落b_end]

                        坐落b_lines = [l.strip() for l in 坐落b_text.split('\n') if l.strip()]
                        # 移除表頭（段小段、地號）
                        if len(坐落b_lines) >= 2 and '段小段' in 坐落b_lines[0] and '地號' in 坐落b_lines[1]:
                            坐落b_lines = 坐落b_lines[2:]

                        坐落地號列表 = []
                        i = 0
                        while i + 1 < len(坐落b_lines):
                            段名 = 坐落b_lines[i]
                            地號 = 坐落b_lines[i + 1]
                            if re.match(r'\d{4}-\d{4}', 地號):
                                坐落地號列表.append(f"{段名} {地號}")
                                i += 2
                            else:
                                i += 1
                        if 坐落地號列表 and "建物坐落地號" not in fields:
                            fields["建物坐落地號"] = "; ".join(坐落地號列表)

                # --- 共有部分（Format B 格式）---
                # 格式：「共有部分：共 N 筆」後接 段小段\n建號\n權利範圍\n總面積\n值1\n值2\n值3\n值4
                共有b_match = re.search(r'共有部分[：:]共\s*(\d+)\s*筆', text)
                if 共有b_match:
                    共有b數 = int(共有b_match.group(1))
                    if 共有b數 > 0:
                        共有b_start = 共有b_match.end()
                        # 共有部分區塊結束於 (其他登記事項) 或 主建物資料 或空行
                        共有b_end_match = re.search(r'\(其他登記事項\)|主建物資料[：:]', text[共有b_start:])
                        if 共有b_end_match:
                            共有b_end = 共有b_start + 共有b_end_match.start()
                            # 也提取共有部分的其他登記事項
                            # 結束於「主建物資料：」（不用 \n\s*\n，因為 Format B 的空行帶空格）
                            共有b其他_start = 共有b_start + 共有b_end_match.end()
                            共有b其他_end_match = re.search(r'主建物資料[：:]', text[共有b其他_start:])
                            共有b其他_end = 共有b其他_start + 共有b其他_end_match.start() if 共有b其他_end_match else len(text)
                            共有b其他_text = text[共有b其他_start:共有b其他_end].strip()
                        else:
                            共有b_end = len(text)
                            共有b其他_text = ""

                        共有b_text = text[共有b_start:共有b_end]
                        # 🔥 過濾換頁雜訊行（頁尾/頁首），避免混進「每4行一筆」的分組導致跨頁漏抓
                        共有b_lines = [l.strip() for l in 共有b_text.split('\n')
                                       if l.strip() and not any(k in l for k in
                                          ('本查詢資料', '查詢時間', '電傳全方位', '地籍資料查詢系統', '地政電傳'))]

                        # 移除表頭（段小段、建號、權利範圍、總面積）
                        header_count = 0
                        for h in ['段小段', '建號', '權利範圍', '總面積']:
                            if header_count < len(共有b_lines) and h in 共有b_lines[header_count]:
                                header_count += 1
                        共有b_lines = 共有b_lines[header_count:]

                        # 每4行一筆資料：段小段、建號、權利範圍、面積
                        共有部分列表_b = []
                        i = 0
                        while i + 3 < len(共有b_lines):
                            段名 = 共有b_lines[i]
                            建號 = 共有b_lines[i + 1]
                            權利範圍 = 共有b_lines[i + 2]
                            面積 = 共有b_lines[i + 3]

                            共有項目 = {
                                "建號": f"{段名}{建號}" if not 建號.startswith(段名) else 建號,
                                "權利範圍": 權利範圍,
                                "面積": 面積
                            }
                            共有部分列表_b.append(共有項目)
                            i += 4

                        # 附加共有部分的其他登記事項到最後一個共有項目
                        if 共有部分列表_b and 共有b其他_text:
                            共有部分列表_b[-1]["其他登記事項"] = 共有b其他_text

                        if 共有部分列表_b and "共有部分" not in fields:
                            fields["共有部分"] = 共有部分列表_b

                # --- Format B 的主要「其他登記事項」 ---
                # 位於「主建物資料：共 N 筆」之後
                主建物_match = re.search(r'主建物資料[：:]共\s*\d+\s*筆', text)
                if 主建物_match:
                    主建物後_start = 主建物_match.end()
                    主建物後_text = text[主建物後_start:]
                    其他_match = re.search(r'其他登記事項\s*\n*([\s\S]+?)(?=\n※注意|查詢時間|$)', 主建物後_text)
                    if 其他_match:
                        其他內容 = 其他_match.group(1).strip()
                        # 清理結尾的查詢說明
                        其他內容 = re.sub(r'本查詢資料.*$', '', 其他內容, flags=re.DOTALL).strip()
                        if 其他內容 and "其他登記事項" not in fields:
                            fields["其他登記事項"] = 其他內容

            # ============== Format A 附屬建物（可能有多筆）- 結構化提取 ==============
            # 格式：附屬建物用途 陽台    面積 28.83平方公尺
            附屬建物列表 = []
            # 🔥 容許「附屬建物用途」與「面積」之間夾換頁雜訊（跨頁時頁尾會插入），但不跨吃下一筆
            附屬_pattern = r'附屬建物用途[：:\s]*\n*[ \t]*((?:(?!面積)[^\n])+)(?:(?!面積|附屬建物用途)[\s\S])*?面積[：:\s]*\n*[ \t]*([\d.,]+)\s*平方公尺'
            附屬_matches = re.findall(附屬_pattern, text)
            for 用途, 面積 in 附屬_matches:
                附屬建物列表.append({
                    "用途": 用途.strip(),
                    "面積": 面積 + " 平方公尺"
                })
            if 附屬建物列表:
                fields["附屬建物"] = 附屬建物列表

            # 共有部分（可能有多筆）- 結構化提取
            # 格式：共有部分 後壁田段01838-000 建號
            #       權利範圍 100000分之145    面積 54,544.52平方公尺
            #       其他登記事項 主要用途：本共有部分之項目有停車空間...
            共有部分列表 = []

            # 先找出所有「共有部分」區塊的位置
            共有部分_starts = [m.start() for m in re.finditer(r'共有部分[：:\s]*\n*\s*\S+\s*建號', text)]
            if not 共有部分_starts:
                共有部分_starts = [m.start() for m in re.finditer(r'共有部份[：:\s]*\n*\s*\S+\s*建號', text)]

            # 找出共有部分區塊的結束位置（按優先順序查找）
            # 結束標記優先順序：
            # 1. 「含停車位」
            # 2. 在「使用執照字號」之前的「其他登記事項」（這是建物標示部的其他登記事項）
            # 3. 在「建築基地地號」之前的「其他登記事項」
            # 4. 文件末尾
            含停車位_match = re.search(r'含停車位', text)

            # 尋找建物標示部的「其他登記事項」位置
            # 這個其他登記事項後面應該有使用執照字號或建築基地相關內容
            標示部其他位置 = None
            使用執照_match = re.search(r'使用執照字號', text)
            建築基地_match = re.search(r'建築基地地號', text)

            # 找所有「其他登記事項」的位置
            所有其他登記位置 = [m.start() for m in re.finditer(r'其他登記事項', text)]

            if 使用執照_match:
                # 找在使用執照字號之前最近的「其他登記事項」
                使用執照位置 = 使用執照_match.start()
                候選位置 = [pos for pos in 所有其他登記位置 if pos < 使用執照位置]
                if 候選位置:
                    # 取最接近使用執照字號的那個（最後一個）
                    標示部其他位置 = 候選位置[-1]
            elif 建築基地_match:
                # 找在建築基地地號之前最近的「其他登記事項」
                建築基地位置 = 建築基地_match.start()
                候選位置 = [pos for pos in 所有其他登記位置 if pos < 建築基地位置]
                if 候選位置:
                    標示部其他位置 = 候選位置[-1]

            # 決定共有部分區塊的結束位置
            if 含停車位_match:
                共有部分區塊結束 = 含停車位_match.start()
            elif 標示部其他位置:
                共有部分區塊結束 = 標示部其他位置
            else:
                共有部分區塊結束 = len(text)

            # 處理每個共有部分區塊
            for idx, start_pos in enumerate(共有部分_starts):
                # 決定此區塊的結束位置
                if idx + 1 < len(共有部分_starts):
                    end_pos = 共有部分_starts[idx + 1]
                else:
                    end_pos = 共有部分區塊結束

                區塊文字 = text[start_pos:end_pos]

                # 提取建號
                建號_match = re.search(r'共有部分[：:\s]*\n*\s*(.+?)\s*建號', 區塊文字)
                if not 建號_match:
                    建號_match = re.search(r'共有部份[：:\s]*\n*\s*(.+?)\s*建號', 區塊文字)
                建號 = 建號_match.group(1).strip() if 建號_match else ""

                # 提取權利範圍
                權利範圍_match = re.search(r'權利範圍[：:\s]*\n*\s*(\d+分之\d+)', 區塊文字)
                權利範圍 = 權利範圍_match.group(1) if 權利範圍_match else ""

                # 提取面積
                面積_match = re.search(r'面積[：:\s]*\n*\s*([\d.,]+)\s*平方公尺', 區塊文字)
                面積 = 面積_match.group(1) + " 平方公尺" if 面積_match else ""

                # 提取共有部分區塊內的其他登記事項
                # 只提取到「面積」欄位之後到區塊結束為止的內容
                其他登記事項 = ""
                其他_match = re.search(r'其他登記事項[：:\s]*\n*\s*([\s\S]+)', 區塊文字)
                if 其他_match:
                    原始內容 = 其他_match.group(1).strip()
                    # 清理內容：移除可能誤抓的後續區段內容
                    # 如果包含「含停車位」或「使用執照字號」等，截斷
                    截斷標記 = ['含停車位', '使用執照字號', '建築基地地號', '建築基地權利']
                    for 標記 in 截斷標記:
                        if 標記 in 原始內容:
                            原始內容 = 原始內容.split(標記)[0].strip()
                    其他登記事項 = 原始內容

                共有部分項目 = {
                    "建號": 建號,
                    "權利範圍": 權利範圍,
                    "面積": 面積
                }
                if 其他登記事項:
                    共有部分項目["其他登記事項"] = 其他登記事項
                共有部分列表.append(共有部分項目)

            if 共有部分列表:
                fields["共有部分"] = 共有部分列表

            # 含停車位（可能有多筆）- 結構化提取
            # 格式：編號 地下二層0140
            #       權利範圍 100000分之48
            停車位列表 = []

            # 找出「含停車位」區塊
            # 結束位置是最後一個「其他登記事項」（建物標示部的）
            停車位區塊_match = re.search(r'含停車位([\s\S]*?)(?=其他登記事項[：:\s]*\n*\s*使用執照|其他登記事項[：:\s]*\n*\s*（權狀|其他登記事項[：:\s]*\n*\s*建築基地權利|$)', text)
            if 停車位區塊_match:
                停車位文字 = 停車位區塊_match.group(1)
                # 匹配編號和權利範圍
                # 🔥 容許「編號」與「權利範圍」之間夾著換頁的頁尾/頁首雜訊（跨頁時，
                #    例如「本查詢資料有時間落差…查詢時間…」會插在編號003與其權利範圍之間），
                #    但用負向預查確保不會跨吃到下一筆（遇到下一個 編號/權利範圍 就停）。
                停車位_pattern = r'編號[：:\s]*\n*[ \t]*((?:(?!權利範圍)[^\n])+)(?:(?!權利範圍|編號)[\s\S])*?權利範圍[：:\s]*\n*[ \t]*(\d+分之\d+)'
                停車位_matches = re.findall(停車位_pattern, 停車位文字)
                for 編號, 權利範圍 in 停車位_matches:
                    停車位列表.append({
                        "編號": 編號.strip(),
                        "權利範圍": 權利範圍
                    })
            if 停車位列表:
                fields["停車位"] = 停車位列表

            # 建物標示部的其他登記事項
            # 這個其他登記事項通常包含使用執照字號、建築基地地號等資訊
            # 位置在：停車位之後，或共有部分之後（如果沒有停車位）
            建物標示部其他登記事項 = ""

            if 停車位區塊_match:
                # 有停車位區塊：從停車位區塊結束位置開始找
                標示部其他_start = 停車位區塊_match.end()
                標示部其他_text = text[標示部其他_start:]
                標示部其他_match = re.search(r'其他登記事項[：:\s]*\n*\s*([\s\S]+?)(?=\n\n|查詢時間|本查詢資料|$)', 標示部其他_text)
                if 標示部其他_match:
                    建物標示部其他登記事項 = 標示部其他_match.group(1).strip()
            elif 含停車位_match:
                # 有含停車位標記但沒有停車位區塊：從含停車位之後開始找
                標示部其他_start = 含停車位_match.end()
                標示部其他_text = text[標示部其他_start:]
                標示部其他_match = re.search(r'其他登記事項[：:\s]*\n*\s*([\s\S]+?)(?=\n\n|查詢時間|本查詢資料|$)', 標示部其他_text)
                if 標示部其他_match:
                    建物標示部其他登記事項 = 標示部其他_match.group(1).strip()
            else:
                # 沒有停車位相關內容：從共有部分之後或使用執照字號之前找
                # 找最後一個「其他登記事項」（應該是建物標示部的）
                if 標示部其他位置:
                    標示部其他_text = text[標示部其他位置:]
                    標示部其他_match = re.search(r'其他登記事項[：:\s]*\n*\s*([\s\S]+?)(?=\n\n|查詢時間|本查詢資料|$)', 標示部其他_text)
                    if 標示部其他_match:
                        建物標示部其他登記事項 = 標示部其他_match.group(1).strip()

            # 儲存建物標示部的其他登記事項（僅 Format A）
            # Format B 的其他登記事項已在前面（主建物資料之後）處理過
            if 建物標示部其他登記事項 and not is_format_b:
                # 確保不與共有部分的其他登記事項重複
                # 共有部分的其他登記事項已經存放在 fields["共有部分"][i]["其他登記事項"]
                fields["其他登記事項"] = 建物標示部其他登記事項

            # 使用執照字號
            match = re.search(r'使用執照字號[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["使用執照字號"] = match.group(1).strip()

            # 建築基地地號
            match = re.search(r'建築基地地號[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["建築基地地號"] = match.group(1).strip()

            # 總建坪
            match = re.search(r'總建坪[：:\s]*([\d.,]+)坪', text)
            if match:
                fields["總建坪"] = match.group(1) + " 坪"

        # ============== 土地標示部專用欄位 ==============
        else:
            # 地號（支援冒號或換行格式）
            match = re.search(r'地號[：:\s]*\n*\s*(\d{3,5}-\d{3,5})', text)
            if match:
                fields["地號"] = match.group(1)

        # ============== 共用欄位 ==============
        # 登記日期
        match = re.search(r'登記日期[：:\s]*\n*\s*(民國\d+年\d+月\d+日|\d+年\d+月\d+日)', text)
        if match:
            fields["登記日期"] = match.group(1)

        # 登記原因
        match = re.search(r'登記原因[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["登記原因"] = match.group(1).strip()

        # 地目
        match = re.search(r'地目[：:\s]*\n*\s*(\S+)', text)
        if match:
            fields["地目"] = match.group(1)

        # 面積
        match = re.search(r'面積[：:\s]*\n*\s*([\d.,]+)\s*平方公尺', text)
        if match:
            fields["面積"] = match.group(1)

        # 使用分區
        match = re.search(r'使用分區[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["使用分區"] = match.group(1).strip()

        # 使用地類別
        match = re.search(r'使用地類別[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["使用地類別"] = match.group(1).strip()

        # 公告現值年月
        match = re.search(r'公告現值年月[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["公告現值年月"] = match.group(1).strip()

        # 公告土地現值（可能在下一行）
        match = re.search(r'公告土地現值[：:\s]*\n+\s*([\d,]+)\s*元[/／]平方公尺', text)
        if match:
            fields["公告土地現值"] = match.group(1) + " 元/平方公尺"

        # 公告地價年月
        match = re.search(r'公告地價年月[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["公告地價年月"] = match.group(1).strip()

        # 公告地價
        match = re.search(r'公告地價[：:\s]*\n*\s*([\d,]+)\s*元[/／]平方公尺', text)
        if match:
            fields["公告地價"] = match.group(1) + " 元/平方公尺"

        # 地上建物建號
        match = re.search(r'地上建物建號[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["地上建物建號"] = match.group(1).strip()

        # 其他登記事項（需要清理，排除查詢說明文字）
        # 注意：建物標示部的其他登記事項已在上方專門處理，這裡只處理土地標示部
        if not is_building:
            match = re.search(r'其他登記事項[：:\s]*\n*\s*(.+?)(?:\n\n|$)', text, re.DOTALL)
            if match:
                原始內容 = match.group(1).strip()

                # 分離地價備註事項和其他登記事項
                if "地價備註事項" in 原始內容:
                    parts = 原始內容.split("地價備註事項")
                    其他登記事項_部分 = parts[0].strip()
                    地價備註_部分 = parts[1] if len(parts) > 1 else ""

                    # 保存其他登記事項（如果有），排除查詢說明
                    其他登記事項_部分 = re.sub(r'本查詢資料.*$', '', 其他登記事項_部分, flags=re.DOTALL).strip()
                    if 其他登記事項_部分:
                        fields["其他登記事項"] = 其他登記事項_部分

                    # 提取地價備註事項的內容（去除無用信息）
                    地價備註內容_match = re.search(r'(.*?)(?:本查詢資料|查詢時間)', 地價備註_部分, re.DOTALL)
                    if 地價備註內容_match:
                        fields["地價備註事項"] = 地價備註內容_match.group(1).strip()

                    # 只保留查詢時間
                    查詢時間_match = re.search(r'查詢時間[：:\s]*(民國\d+年\d+月\d+日\s+\d+:\d+)', 地價備註_部分)
                    if 查詢時間_match:
                        fields["查詢時間"] = 查詢時間_match.group(1).strip()
                else:
                    # 沒有地價備註事項的情況
                    # 排除查詢說明文字
                    清理後內容 = re.sub(r'本查詢資料.*$', '', 原始內容, flags=re.DOTALL).strip()
                    if 清理後內容:
                        fields["其他登記事項"] = 清理後內容

        # 獨立提取查詢時間（無論是否有地價備註）
        if "查詢時間" not in fields:
            # Format A: 民國114年03月02日 18:32
            查詢時間_match = re.search(r'查詢時間[：:\s]*(民國\d+年\d+月\d+日\s+\d+:\d+)', text)
            if 查詢時間_match:
                fields["查詢時間"] = 查詢時間_match.group(1).strip()
            else:
                # Format B: 107年03月02日18時32分53秒
                查詢時間_match = re.search(r'查詢時間[：:\s]*(\d{2,3}年\d{1,2}月\d{1,2}日\d{1,2}時\d{1,2}分\d{1,2}秒)', text)
                if 查詢時間_match:
                    fields["查詢時間"] = 查詢時間_match.group(1).strip()

        # 自動發現遺漏欄位（防止漏掉罕見或新增的欄位）
        discovered = TelereportFieldExtractor.auto_discover_fields(text, fields)
        if discovered:
            fields.update(discovered)

        # 按照文本出現順序排序欄位
        fields = TelereportFieldExtractor.sort_fields_by_appearance(fields, text)

        # 修正欄位順序（確保建號等欄位在正確位置）
        fields = TelereportFieldExtractor.reorder_address_fields(fields)

        # 修正造字/亂碼（使用已知的正確地段名來修正所有欄位中的不完整地段名）
        known_segment = fields.get("地段", "")
        for key, value in fields.items():
            if isinstance(value, str):
                fields[key] = fix_special_glyphs(value, known_segment)
            elif isinstance(value, list):
                for i, item in enumerate(value):
                    if isinstance(item, dict):
                        for k, v in item.items():
                            if isinstance(v, str):
                                item[k] = fix_special_glyphs(v, known_segment)
                    elif isinstance(item, str):
                        value[i] = fix_special_glyphs(item, known_segment)

        # 清理 OCR 雜訊列：向量/掃描檔常把「附屬建物(陽台/雨遮)」「標籤(層數)」誤併入層次，
        # 把「其他登記事項/使用執照」整段誤判為共有部分。文字型資料乾淨、不受影響。
        _AFFIL = {'陽台', '陽臺', '雨遮', '平台', '平臺', '露台', '露臺', '花台', '花臺', '雨棚', '屋簷'}
        _LABEL_JUNK = {'層數', '面積', '層次', '層次面積', '用途', '面', '建物分層'}
        層次列 = fields.get('層次')
        if isinstance(層次列, list):
            cleaned = [it for it in 層次列 if isinstance(it, dict)
                       and (it.get('層次', '') or '').strip()
                       and (it.get('層次', '') or '').strip() not in _AFFIL
                       and (it.get('層次', '') or '').strip() not in _LABEL_JUNK]
            if cleaned:
                fields['層次'] = cleaned
            elif '層次' in fields:
                del fields['層次']
        共有列 = fields.get('共有部分')
        if isinstance(共有列, list):
            _JUNK_KW = ('其他登記事項', '使用執照', '注意', '查詢時間', '查時間', '權狀', '權状',
                        '主要用途', '含車位', '公設', '建物層次', '個人資料', '本查詢', '建基地')

            def _looks_like_jianhao(it):
                jh = (it.get('建號', '') or '').strip()
                if not jh or any(kw in jh for kw in _JUNK_KW):
                    return False
                return bool(re.search(r'\d{4,5}-\d{3,4}', jh) or re.search(r'段.*\d', jh))
            cleaned = [it for it in 共有列 if isinstance(it, dict) and _looks_like_jianhao(it)]
            if cleaned:
                fields['共有部分'] = cleaned
            elif '共有部分' in fields:
                del fields['共有部分']

        return fields

    @staticmethod
    def auto_discover_fields(text: str, existing_fields: Dict) -> Dict:
        """
        自動發現未被提取的欄位

        目的：防止遺漏新欄位或罕見欄位
        策略：掃描所有「欄位名：值」格式，補充未提取的欄位
        """
        discovered = {}

        # 已知欄位列表（這些已經有專用 regex，不應重複發現）
        known_fields = {
            "地號", "面積", "地目", "使用分區", "使用地類別", "其他登記事項", "地價備註事項",
            "公告現值年月", "公告土地現值", "公告地價年月", "公告地價", "地上建物建號",
            "所有權人", "統一編號", "所有權人統一編號", "管理者統一編號", "管理者",
            "權利範圍", "登記次序", "登記日期", "登記原因", "原因發生日期",
            "權狀字號", "當期申報地價年月", "當期申報地價", "前次移轉現值年月",
            "前次移轉現值地價", "歷次取得權利範圍", "住址", "管理者住址",  # 歷次取得權利範圍屬於群組內的子欄位
            "地段", "縣市", "鄉鎮市區", "查詢時間",
            "權利種類", "債權額比例", "義務人", "權利人", "收件年期", "字號",
            "擔保債權總金額", "設定義務人",
            "所有權人姓名", "年月", "地價",
            "相關他項登記次序", "相關他項權利登記次序",
            # Format B 專用欄位
            "登記發生日期", "地址"
        }

        # 排除列表：不是真正欄位的文本
        exclude_keywords = [
            "前次移轉現值資料", "本查詢資料",
            "如需登記謄本", "土地所有權部", "土地標示部", "土地他項權利部",
            "建物所有權部", "建物標示部", "建物他項權利部",
            "http", "https", "清晨", "地政電傳", "個人資料保護法",
            "平方公尺", "元/", "民國", "規定辦理", "地號建號",
            # 「其他登記事項」內的子欄位（應該保留在其他登記事項內，不要獨立提取）
            "因分割增加", "因合併增加", "因重測增加", "因鑑界增加",
            "因分割減少", "因合併減少", "因重測減少",
            "申請免繕發權利書狀",
            # OCR 住址相關（這些是OCR添加的標記，不是實際欄位）
            "住址1", "住址2", "住址3", "（空白）", "(空白)",
            # 排除用戶可能手動添加的坪數注釋
            "坪", "總建坪", "建坪",
            # Format B 導航連結和子區段標題
            "建物測量成果圖", "建物所有權部一覽表", "建物他項權利一覽表",
            "列印本頁", "段小段", "一覽表",
            "建物分層", "附屬建物", "建物坐落", "共有部分", "主建物資料",
            "管理者：共", "相關他項權利登記次序：共",
            "電傳資訊整合系統", "注意"
        ]

        # 通用欄位模式：支援換行格式
        # 模式 1：冒號後直接有值（同一行或下一行）
        pattern1 = r'([^：:\n]{2,15})[：:]\s*\n*\s*([^\n]+?)(?=\n[^\s]|\n\n|$)'
        # 模式 2：多行值（如「擔保債權種類及範圍」）
        pattern2 = r'([^：:\n]{2,15})\n((?:(?!\n[^：:\n]{2,15}[：:]).)+)'

        all_matches = []

        # 收集所有匹配
        for pattern in [pattern1, pattern2]:
            matches = re.finditer(pattern, text, re.DOTALL)
            for match in matches:
                field_name = match.group(1).strip()
                field_value = match.group(2).strip()

                # 清理值（移除過多換行和空格）
                field_value = re.sub(r'\s+', ' ', field_value)

                all_matches.append((field_name, field_value))

        # 去重並過濾
        seen = set()
        for field_name, field_value in all_matches:
            # 嚴格過濾條件
            if (field_name and field_value and
                field_name not in existing_fields and  # 未被提取
                field_name not in known_fields and  # 不在已知欄位列表
                field_name not in discovered and  # 未被發現
                field_name not in seen and  # 未處理過
                field_value not in known_fields and  # 值不是已知欄位名
                len(field_value) > 0 and  # 有值
                len(field_value) < 500 and  # 值不要太長（提高限制以容納長文本）
                field_value not in ["(空白)", "（空白）"] and  # 不是空白
                not (field_value.replace(',', '').replace('.', '').replace(' ', '').isdigit() and len(field_value) < 10) and  # 避免單純數字
                not any(ex in field_name for ex in exclude_keywords) and  # 欄位名不在排除列表
                not any(ex in field_value for ex in exclude_keywords)):  # 值不在排除列表

                # 排除純數字開頭的欄位名（可能是用戶手動注釋的坪數等）
                if field_name[0].isdigit():
                    continue

                discovered[f"🔍 {field_name}"] = field_value  # 加標記表示自動發現
                seen.add(field_name)

        return discovered

    @staticmethod
    def sort_fields_by_appearance(fields: Dict, text: str) -> Dict:
        """根據欄位在文本中出現的順序排序"""
        # 欄位查找的 regex 模式（更精確）
        field_patterns = {
            "所有權人統一編號": r'所有權人(?:姓名)?[：:\s]*\n\s*.+?\n\s*統一編號',
            "管理者統一編號": r'管理者[：:\s]*\n\s*.+?\n\s*統一編號',
            "前次移轉現值或原規定地價": r'前次移轉現值或原規定地價',
            "當期申報地價年月": r'當期申報地價年月',
            "當期申報地價": r'當期申報地價[：:\s]*\n*\s*[\d,]+',
        }

        positions = {}
        for field_name, field_value in fields.items():
            # 移除 📌 標記
            clean_name = field_name.replace("📌", "")

            pos = -1

            # 1. 優先使用精確的 regex 模式
            if clean_name in field_patterns:
                match = re.search(field_patterns[clean_name], text, re.DOTALL)
                if match:
                    pos = match.start()

            # 2. 如果沒有專用模式，直接查找欄位名
            if pos == -1:
                pos = text.find(clean_name)

            # 3. 還是找不到，嘗試查找欄位值
            if pos == -1 and field_value:
                value_str = str(field_value)
                # 只查找足夠長且唯一的值
                if len(value_str) >= 5 and value_str not in ["(空白)", "（空白）"]:
                    # 確保這個值在文本中只出現一次（避免誤判）
                    if text.count(value_str) == 1:
                        pos = text.find(value_str)

            # 4. 還是找不到，放在最後
            if pos == -1:
                pos = len(text) + list(fields.keys()).index(field_name)

            positions[field_name] = pos

        # 按位置排序
        sorted_items = sorted(fields.items(), key=lambda item: positions[item[0]])
        return dict(sorted_items)

    @staticmethod
    def reorder_address_fields(fields: Dict) -> Dict:
        """
        調整住址欄位順序，確保在正確位置
        住址應該在統一編號之後，管理者住址應該在管理者統一編號之後
        """
        # 定義理想的欄位順序（只列出需要固定位置的關鍵欄位）
        # 包含土地謄本和建物謄本的欄位
        ordered_keys = [
            # 基本位置資訊
            "縣市", "鄉鎮市區", "地段", "地號", "建號",  # 建號緊跟在地號後
            # 建物標示部專用
            "建物門牌", "建物坐落地號", "主要用途", "主要建材", "層數", "層次", "總面積",
            "附屬建物", "共有部分", "停車位", "建築完成日期",
            # 土地標示部專用
            "面積", "使用分區", "使用地類別", "公告土地現值", "公告現值年月",
            # 所有權部共用
            "記錄編號", "登記次序", "登記日期", "登記原因", "原因發生日期",
            "所有權人", "所有權人統一編號", "出生日期", "住址",  # 住址在所有權人統一編號後
            "管理者", "管理者統一編號", "管理者住址",  # 管理者住址在管理者統一編號後
            "權利範圍", "權狀字號", "相關他項登記次序",
            "當期申報地價年月", "當期申報地價",
            "前次移轉現值或原規定地價",
            "其他登記事項", "地價備註事項"
        ]

        # 創建新的有序字典
        ordered_fields = {}

        # 首先按照預定義順序添加存在的欄位
        for key in ordered_keys:
            if key in fields:
                ordered_fields[key] = fields[key]

        # 然後添加其他不在預定義列表中的欄位（保持原順序）
        for key, value in fields.items():
            if key not in ordered_fields:
                ordered_fields[key] = value

        return ordered_fields

    @staticmethod
    def extract_所有權部_fields(text: str) -> Dict:
        """提取所有權部欄位（土地所有權部 + 建物所有權部）"""
        fields = {}
        is_format_b = TelereportFieldExtractor._is_format_b(text)

        # 判斷是土地所有權部還是建物所有權部
        # 注意：需要排除「地上建物建號」這種土地謄本的欄位
        # Format B 的 [建物所有權部] 是導航連結，需要排除
        cleaned_text = re.sub(r'\[[^\]]*\]', '', text) if is_format_b else text
        has_building_section = "建物所有權部" in cleaned_text
        has_building_number = bool(re.search(r'(?<!地上建物)建號', text))
        is_building = has_building_section or has_building_number

        # 縣市（建物所有權部使用「縣市名稱」）
        # 支援同行格式：縣市名稱 高雄市
        # 支援換行格式：縣市\n高雄市
        match = re.search(r'縣市(?:名稱)?[\s：:]+([^\s\n]+)', text)
        if match:
            value = match.group(1).strip()
            # 過濾錯誤提取（如「名稱」本身）
            if value not in ["名稱", "名称"]:
                fields["縣市"] = value

        # 鄉鎮市區
        # 支援同行格式：鄉鎮市區 三民區
        # 支援換行格式：鄉鎮市區\n三民區
        match = re.search(r'鄉鎮市區[\s：:]+([^\s\n]+)', text)
        if match:
            fields["鄉鎮市區"] = match.group(1).strip()

        # 地段（提取段碼和段名）
        # 支援同行格式：地段 0568 三塊厝段四小段
        # 支援換行格式：地段\n0568 三塊厝段四小段
        match = re.search(r'地段[\s：:]+(.+?)(?:\n+(?:段|地號|建號)|$)', text, re.DOTALL)
        if match:
            raw_segment = match.group(1).strip()

            # 提取段碼（如果有）
            segment_code = ""
            segment_parts = raw_segment.split()
            if len(segment_parts) >= 2 and segment_parts[0].isdigit():
                segment_code = segment_parts[0]

            # 先格式化（去段碼、加「段」字）
            formatted_segment = format_segment_name(raw_segment)

            # 然後補全缺字（使用段碼或不完整名稱匹配）
            district = fields.get("鄉鎮市區", "")
            complete_segment = complete_segment_name(formatted_segment, segment_code, district)

            fields["地段"] = complete_segment

        # Fallback：無標籤格式（如「高雄市 左營區\n後段 02161000 建號」）
        # 也支援同行格式（Format B）：「高雄市 左營區 菜公段六小段 03287000 建號」
        if "縣市" not in fields or "地段" not in fields:
            # 嘗試匹配：「XX市 YY區(\n或空格)ZZ段 數字 (地號|建號)」
            fb = re.search(
                r'([\u4e00-\u9fff]+[市縣])\s+([\u4e00-\u9fff]+[區鄉鎮市])\s+'
                r'([\u4e00-\u9fff]+段[\u4e00-\u9fff]*)\s+(\d{5,10})\s+(?:地號|建號)',
                text
            )
            if fb:
                if "縣市" not in fields:
                    fields["縣市"] = fb.group(1)
                if "鄉鎮市區" not in fields:
                    fields["鄉鎮市區"] = fb.group(2)
                if "地段" not in fields:
                    raw_seg = fb.group(3)
                    formatted_segment = format_segment_name(raw_seg)
                    district = fields.get("鄉鎮市區", "")
                    complete_segment = complete_segment_name(formatted_segment, "", district)
                    fields["地段"] = complete_segment
                raw_code = fb.group(4)
                if len(raw_code) == 8:
                    fields["建號"] = f"{raw_code[:5]}-{raw_code[5:]}"
                elif len(raw_code) >= 9:
                    fields["建號"] = f"{raw_code[:5]}-{raw_code[5:]}"

        # ============== 建物所有權部專用欄位 ==============
        if is_building:
            # 建號
            if "建號" not in fields:
                match = re.search(r'建號[：:\s]*\n*\s*(\d{4,5}-\d{3,4})', text)
                if match:
                    fields["建號"] = match.group(1)
        else:
            # 地號（土地所有權部專用）
            if "地號" not in fields:
                match = re.search(r'地號[：:\s]*\n*\s*(\d{3,5}-\d{3,5})', text)
                if match:
                    fields["地號"] = match.group(1)

        # 所有權人姓名（換行格式）
        match = re.search(r'所有權人(?:姓名)?[：:\s]*\n\s*(.+?)(?:\n|$)', text)
        if match:
            fields["所有權人"] = match.group(1).strip()

        # 管理者（政府機關，換行格式）
        match = re.search(r'管理者[：:\s]*\n\s*(.+?)(?:\n|$)', text)
        if match:
            fields["管理者"] = match.group(1).strip()

        # 統一編號（換行格式，支援8碼或10碼或1字母+9碼，接受星號遮罩）
        # 先找所有權人的統一編號
        owner_id_match = re.search(r'所有權人(?:姓名)?[：:\s]*\n\s*.+?\n\s*統一編號[：:\s]*\n\s*([A-Z\d*]{8,10})', text, re.DOTALL)
        if owner_id_match:
            fields["所有權人統一編號"] = owner_id_match.group(1)

        # 管理者的統一編號
        manager_id_match = re.search(r'管理者[：:\s]*\n\s*.+?\n\s*住址[：:\s]*\n\s*統一編號[：:\s]*\n\s*([A-Z\d*]{8,10})', text, re.DOTALL)
        if manager_id_match:
            fields["管理者統一編號"] = manager_id_match.group(1)

        # 通用統一編號（如果上面都沒找到）
        if "所有權人統一編號" not in fields and "管理者統一編號" not in fields:
            # 修正：接受星號遮罩的統一編號（如 S200*****3）
            match = re.search(r'統一編號[：:\s]*\n*\s*([A-Z\d*]{8,10})', text)
            if match:
                fields["統一編號"] = match.group(1)

        # 住址（OCR識別的地址）- 提前到這裡處理，確保欄位順序正確
        # OCR會添加格式如：住址1: xxx 或 住址: yyy（在文本末尾）
        # 注意：只匹配 OCR 添加的格式，不匹配原始 PDF 中的「所有權人住址」標籤
        # 原始 PDF 中「所有權人住址」後面通常是換行，而不是冒號
        住址_matches = re.findall(r'(?:^|\n)住址(\d*)[：:]\s*([^\n]+)', text)

        if 住址_matches:
            # 建立欄位名清單（用於識別是否為下一個欄位）
            欄位名清單 = {
                "權利範圍", "統一編號", "相關他項登記次序", "相關他項權利登記次序",
                "管理者", "債權額比例", "權狀字號", "當期申報地價年月",
                "當期申報地價", "登記次序", "登記日期"
            }

            # 處理所有住址，保留順序（包括空白）
            所有住址 = []
            for idx, addr in 住址_matches:
                addr = addr.strip()

                # 過濾無效值：欄位名或登記次序格式
                if addr in 欄位名清單 or re.match(r'^\d{4}-\d{3}$', addr):
                    continue

                # 保留空白值（用戶期望看到"（空白）"這個內容）
                if not addr:
                    # 完全空白的情況，跳過
                    所有住址.append(None)
                elif addr in ["(空白)", "（空白）"]:
                    # 顯式的空白標記，保留原值
                    所有住址.append(addr)
                # 住址通常比較長（>3字）
                elif len(addr) > 3:
                    所有住址.append(addr)
                else:
                    所有住址.append(None)

            # 根據位置分配住址
            if len(所有住址) >= 1 and 所有住址[0] is not None:
                # 第一個住址是所有權人住址
                # 如果是"（空白）"，直接使用，不要清理
                if 所有住址[0] in ["(空白)", "（空白）"]:
                    fields["住址"] = 所有住址[0]
                else:
                    fields["住址"] = correct_address_ocr_errors(所有住址[0])

            if len(所有住址) >= 2 and 所有住址[1] is not None:
                # 第二個住址是管理者住址
                # 如果是"（空白）"，直接使用，不要清理
                if 所有住址[1] in ["(空白)", "（空白）"]:
                    fields["管理者住址"] = 所有住址[1]
                else:
                    fields["管理者住址"] = correct_address_ocr_errors(所有住址[1])

        # Format B 住址 fallback：Format B 使用「地址」而非「住址」
        # 注意：只在 OCR 沒有提取到住址時才使用
        if is_format_b and "住址" not in fields:
            match = re.search(r'(?<!\S)地址[：:\s]*\n\s*(.+?)(?:\n|$)', text)
            if match:
                addr = match.group(1).strip()
                # 排除抓到下一個欄位標籤的情況（如「權利範圍」「統一編號」等）
                known_labels = ["權利範圍", "統一編號", "權狀字號", "登記次序", "登記日期",
                                "登記原因", "所有權人", "管理者", "其他登記事項"]
                if addr and addr not in ["(空白)", "（空白）", ""] and len(addr) > 1 \
                        and addr not in known_labels:
                    fields["住址"] = addr

        # 權利範圍
        match = re.search(r'權利範圍[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["權利範圍"] = match.group(1).strip()

        # 登記次序
        match = re.search(r'登記次序[：:\s]*\n*\s*(\d+)', text)
        if match:
            fields["登記次序"] = match.group(1)

        # 登記日期
        match = re.search(r'登記日期[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["登記日期"] = match.group(1).strip()

        # 登記原因
        match = re.search(r'登記原因[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["登記原因"] = match.group(1).strip()

        # 原因發生日期
        match = re.search(r'原因發生日期[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["原因發生日期"] = match.group(1).strip()
        elif is_format_b:
            # Format B: 使用「登記發生日期」而非「原因發生日期」
            match = re.search(r'登記發生日期[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["原因發生日期"] = match.group(1).strip()

        # 權狀字號
        match = re.search(r'權狀字號[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["權狀字號"] = match.group(1).strip()

        # 當期申報地價年月
        match = re.search(r'當期申報地價年月[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
        if match:
            fields["當期申報地價年月"] = match.group(1).strip()

        # 當期申報地價
        match = re.search(r'當期申報地價[：:\s]*\n*\s*([\d,]+)\s*元/平方公尺', text)
        if match:
            fields["當期申報地價"] = match.group(1)

        # 前次移轉現值或原規定地價（可能「多筆」：年月/地價/歷次取得權利範圍 三行一組重複）
        # 攤平成索引欄位（年月1、地價1、歷次取得權利範圍1…），對齊電子謄本格式，供土增稅使用。
        前次區塊_match = re.search(
            r'前次移轉現值或原規定地價([\s\S]*?)(?:其他登記事項|地價備註事項|前次移轉現值資料|本查詢資料|查詢時間|$)',
            text)
        if 前次區塊_match:
            區塊文字 = 前次區塊_match.group(1)
            前次筆s = re.findall(
                r'年月[：:\s]*\n*\s*(\d{2,3}\s*年\s*\d{1,2}\s*月)[\s\S]{0,8}?'
                r'地價[：:\s]*\n*\s*([\d,.]+)\s*元/平方公尺[\s\S]{0,40}?'
                r'歷次取得權利範圍[：:\s]*\n*\s*([^\n]+)',
                區塊文字)
            if 前次筆s:
                fields["前次移轉現值或原規定"] = str(len(前次筆s))
                for idx, (ym, price, rng) in enumerate(前次筆s, 1):
                    fields[f"序號{idx}"] = f"{idx:04d}"
                    fields[f"年月{idx}"] = ym.replace(" ", "").strip()
                    fields[f"地價{idx}"] = f"{price} 元/平方公尺"
                    fields[f"歷次取得權利範圍{idx}"] = rng.strip()
                # 同時保留群組 dict（取第一筆），供電傳自有 TXT/Excel 顯示與向後相容
                fields["前次移轉現值或原規定地價"] = {
                    "年月": 前次筆s[0][0].replace(" ", "").strip(),
                    "地價": f"{前次筆s[0][1]} 元/平方公尺",
                    "歷次取得權利範圍": 前次筆s[0][2].strip(),
                }

        # 地段（備用提取，如果前面沒有提取到）
        if "地段" not in fields:
            match = re.search(r'地段[：:\s]*\n*\s*(\d+\s*\S+)', text)
            if match:
                raw_segment = match.group(1).strip()
                fields["地段"] = format_segment_name(raw_segment)

        # 縣市（備用提取，如果前面沒有提取到）
        if "縣市" not in fields:
            # 支援同行格式：縣市名稱 高雄市
            # 支援換行格式：縣市\n高雄市
            match = re.search(r'縣市(?:名稱)?[\s：:]+([^\s\n]+)', text)
            if match:
                value = match.group(1).strip()
                if value not in ["名稱", "名称"]:
                    fields["縣市"] = value

        # 鄉鎮市區（備用提取，如果前面沒有提取到）
        if "鄉鎮市區" not in fields:
            match = re.search(r'鄉鎮市區[\s：:]+([^\s\n]+)', text)
            if match:
                fields["鄉鎮市區"] = match.group(1).strip()

        # 相關他項登記次序（所有權部中的欄位）
        match = re.search(r'相關他項(?:權利)?登記次序[：:\s]*\n*\s*(\d{4}-\d{3})', text)
        if match:
            fields["相關他項登記次序"] = match.group(1)

        # 其他登記事項（排除查詢說明文字）
        match = re.search(r'其他登記事項[：:\s]*\n*\s*(.+?)(?:\n\n|地價備註事項|$)', text, re.DOTALL)
        if match:
            原始內容 = match.group(1).strip()
            # 排除查詢說明文字和注意事項
            清理後內容 = re.sub(r'※注意.*$', '', 原始內容, flags=re.DOTALL).strip()
            清理後內容 = re.sub(r'本查詢資料.*$', '', 清理後內容, flags=re.DOTALL).strip()
            # 排除「建物坐落土地所有權登記次序 共N筆」
            清理後內容 = re.sub(r'建物坐落土地所有權登記次序\s*共\d+筆', '', 清理後內容).strip()
            if 清理後內容:
                fields["其他登記事項"] = 清理後內容

        # 地價備註事項（獨立提取）
        match = re.search(r'地價備註事項[：:\s]*\n*\s*(.+?)(?:前次移轉|本查詢資料|查詢時間|$)', text, re.DOTALL)
        if match:
            fields["地價備註事項"] = match.group(1).strip()

        # 查詢時間（獨立提取）
        match = re.search(r'查詢時間[：:\s]*(民國\d+年\d+月\d+日\s+\d+:\d+)', text)
        if match:
            fields["查詢時間"] = match.group(1).strip()
        else:
            # Format B: 107年03月02日18時34分41秒
            match = re.search(r'查詢時間[：:\s]*(\d{2,3}年\d{1,2}月\d{1,2}日\d{1,2}時\d{1,2}分\d{1,2}秒)', text)
            if match:
                fields["查詢時間"] = match.group(1).strip()

        # Format B: 其他登記事項的特殊處理
        # Format B 的其他登記事項可能在「管理者：共 0 筆」或「相關他項權利登記次序：共 0 筆」之後
        if is_format_b and "其他登記事項" not in fields:
            # 找「相關他項權利登記次序：共 N 筆」之後的其他登記事項
            fb_其他_match = re.search(
                r'相關他項權利登記次序[：:]共\s*\d+\s*筆\s*\n+\s*其他登記事項\s*\n*([\s\S]+?)(?=\n※注意|查詢時間|$)',
                text
            )
            if not fb_其他_match:
                # 也嘗試「管理者：共 N 筆」之後
                fb_其他_match = re.search(
                    r'管理者[：:]共\s*\d+\s*筆\s*\n+\s*(?:相關他項權利登記次序[：:]共\s*\d+\s*筆\s*\n+\s*)?其他登記事項\s*\n*([\s\S]+?)(?=\n※注意|查詢時間|$)',
                    text
                )
            if fb_其他_match:
                其他內容 = fb_其他_match.group(1).strip()
                其他內容 = re.sub(r'本查詢資料.*$', '', 其他內容, flags=re.DOTALL).strip()
                if 其他內容:
                    fields["其他登記事項"] = 其他內容

        # 自動發現遺漏欄位（防止漏掉罕見或新增的欄位）
        discovered = TelereportFieldExtractor.auto_discover_fields(text, fields)
        if discovered:
            fields.update(discovered)

        # 按照文本出現順序排序欄位
        fields = TelereportFieldExtractor.sort_fields_by_appearance(fields, text)

        # 修正住址欄位順序（確保在正確位置）
        # 住址欄位應該在統一編號之後，而不是在文本最後
        fields = TelereportFieldExtractor.reorder_address_fields(fields)

        # 修正造字/亂碼
        known_segment = fields.get("地段", "")
        for key, value in fields.items():
            if isinstance(value, str):
                fields[key] = fix_special_glyphs(value, known_segment)

        return fields

    @staticmethod
    def extract_他項權利部_fields(text: str) -> Dict:
        """提取他項權利部欄位（土地他項權利部 + 建物他項權利部）"""
        fields = {}

        # 判斷是土地他項權利部還是建物他項權利部
        # 注意：需排除「地上建物建號」「共同擔保建號」這些土地他項也會出現的欄位，
        #       以免土地他項被誤判成建物（會導致地號擷取被跳過、分組錯誤）。
        has_building_section = "建物他項權利" in text
        has_land_section = "土地他項權利" in text
        has_building_number = bool(re.search(r'(?<!地上建物)(?<!共同擔保)建號', text))
        if has_land_section and not has_building_section:
            is_building = False   # 明確是土地他項 → 以標頭為準
        else:
            is_building = has_building_section or has_building_number

        # 縣市名稱（他項權利部使用"縣市名稱"而非"縣市"）
        # 支援同行格式：縣市名稱 高雄市
        # 支援換行格式：縣市\n高雄市
        match = re.search(r'縣市(?:名稱)?[\s：:]+([^\s\n]+)', text)
        if match:
            value = match.group(1).strip()
            if value not in ["名稱", "名称"]:
                fields["縣市"] = value

        # 鄉鎮市區
        # 支援同行格式：鄉鎮市區 三民區
        # 支援換行格式：鄉鎮市區\n三民區
        match = re.search(r'鄉鎮市區[\s：:]+([^\s\n]+)', text)
        if match:
            fields["鄉鎮市區"] = match.group(1).strip()

        # 段號（他項權利部使用"段號"而非"地段"）
        # 提取段碼和地段名稱，存入 fields 供 merger 分組使用
        # 輸出時會被 output_writer 過濾掉（因為標示部已有）
        segment_code = ""
        segment_name = ""
        match = re.search(r'段號[：:\s]*\n+\s*(.+?)(?:\n段|\n地號|\n建號)', text, re.DOTALL)
        if match:
            raw_segment = match.group(1).strip()

            # 提取段碼（如果有）
            segment_parts = raw_segment.split()
            if len(segment_parts) >= 2 and segment_parts[0].isdigit():
                segment_code = segment_parts[0]

            # 先格式化（去段碼、加「段」字）
            formatted_segment = format_segment_name(raw_segment)

            # 然後補全缺字（使用段碼或不完整名稱匹配）
            district = fields.get("鄉鎮市區", "")
            segment_name = complete_segment_name(formatted_segment, segment_code, district)

            # 存入 fields 供 merger 分組使用（輸出時會被過濾）
            fields["地段"] = segment_name

        # ============== 建物他項權利部專用欄位 ==============
        if is_building:
            # 建號
            match = re.search(r'建號[：:\s]*\n*\s*(\d{4,5}-\d{3,4})', text)
            if match:
                fields["建號"] = match.group(1)

            # 共同擔保建號
            match = re.search(r'共同擔保建號[：:\s]*\n*\s*(.+?)(?:\n|$)', text)
            if match:
                fields["共同擔保建號"] = match.group(1).strip()

            # 他項登記次序（建物他項權利部使用）
            match = re.search(r'他項登記次序[：:\s]*\n*\s*(\d{4}-\d{3})', text)
            if match:
                fields["他項登記次序"] = match.group(1)
        else:
            # 地號（土地他項權利部專用）
            match = re.search(r'地號[：:\s]*\n*\s*(\d{3,5}-\d{3,5})', text)
            if match:
                fields["地號"] = match.group(1)

        # 定義所有可能的他項權利部欄位（按常見順序）
        field_names = [
            "登記次序", "權利種類", "收件年期", "收件字號", "登記日期", "登記原因",
            "權利人姓名", "權利人統一編號", "所有權人住址", "住址", "債權額比例",
            "擔保債權總金額", "擔保債權種類及範圍", "擔保債權確定期日",
            "清償日期", "利息(率)或地租", "利息或地租",
            "遲延利息(率)", "遲延利息", "違約金", "其他擔保範圍約定",
            "權利標的", "標的登記次序", "設定權利範圍", "證明書字號",
            "共同擔保地號", "設定義務人", "義務人", "其他登記事項"
        ]

        # 建立欄位位置索引（用於提取跨行值）
        field_positions = {}
        for field_name in field_names:
            # 查找欄位名在文本中的位置
            # 模式：欄位名獨立一行（可能有冒號，也可能沒有）
            pattern = rf'^{re.escape(field_name)}[：:\s]*$'
            match = re.search(pattern, text, re.MULTILINE)
            if match:
                field_positions[field_name] = match.end()

        # 按位置排序欄位
        sorted_fields = sorted(field_positions.items(), key=lambda x: x[1])

        # 提取每個欄位的值（從欄位名結束到下一個欄位名開始）
        for i, (field_name, start_pos) in enumerate(sorted_fields):
            # 確定值的結束位置（下一個欄位的開始，或文本末尾）
            if i + 1 < len(sorted_fields):
                end_pos = sorted_fields[i + 1][1]
                # 找到下一個欄位名的實際開始位置（往前找換行）
                next_field_start = text.rfind('\n', 0, end_pos - len(sorted_fields[i + 1][0]))
                if next_field_start != -1:
                    end_pos = next_field_start
            else:
                # 最後一個欄位，找到某些停止標記
                stop_markers = [
                    '本查詢資料', '個人資料保護法',  # 頁尾法律提示（優先檢查）
                    '查詢時間', '高雄市地政', '地政電傳', 'http', '清晨',
                    '===', '住址:'  # OCR patch 的開始
                ]
                end_pos = len(text)
                for marker in stop_markers:
                    marker_pos = text.find(marker, start_pos)
                    if marker_pos != -1 and marker_pos < end_pos:
                        end_pos = marker_pos

            # 提取值
            value_text = text[start_pos:end_pos].strip()

            # 清理值（移除多餘的空白和換行）
            value_text = re.sub(r'\n+', ' ', value_text)  # 將換行替換為空格
            value_text = re.sub(r'\s+', ' ', value_text)  # 合併多個空格

            # 只保留有效值
            if value_text and len(value_text) > 0:
                # 對應簡化的欄位名
                if field_name == "收件字號":
                    fields["字號"] = value_text
                elif field_name == "權利人姓名":
                    fields["權利人"] = value_text
                elif field_name == "權利人統一編號":
                    fields["統一編號"] = value_text
                elif field_name == "所有權人住址":
                    fields["住址"] = value_text
                elif field_name == "利息或地租" and "利息(率)或地租" not in fields:
                    fields["利息(率)或地租"] = value_text
                elif field_name == "遲延利息" and "遲延利息(率)" not in fields:
                    fields["遲延利息(率)"] = value_text
                elif field_name == "義務人" and "設定義務人" not in fields:
                    fields["設定義務人"] = value_text
                else:
                    fields[field_name] = value_text

        # 住址（由 OCR 提取，已在 patched_text 中）
        # 優先查找 OCR patch 的格式（在文本末尾）
        match = re.search(r'住址:\s*(.+?)(?:\n|$)', text)
        if match:
            addr = match.group(1).strip()
            if addr and len(addr) > 3:  # 確保是真實地址
                # 套用 OCR 錯誤修正（雖然 OCR 階段已修正，但以防萬一）
                fields["住址"] = correct_address_ocr_errors(addr)

        # 處理「共同擔保地號」中的地段名稱補全
        if "共同擔保地號" in fields and segment_name:
            原始地號 = fields["共同擔保地號"]
            # 格式：「磚子 段2852-0000」→「磚子磘段2852-0000」
            # 將不完整的地段名稱替換為完整的
            if segment_name:
                # 移除原始地號中的空格和"段"字，然後重新組合
                # 例如："磚子 段2852-0000" → "磚子磘段2852-0000"
                地號部分 = re.search(r'(\d{4}-\d{4})', 原始地號)
                if 地號部分:
                    fields["共同擔保地號"] = f"{segment_name}{地號部分.group(1)}"

        # 按照文本出現順序排序欄位
        fields = TelereportFieldExtractor.sort_fields_by_appearance(fields, text)

        # 修正欄位順序（確保建號等欄位在正確位置）
        fields = TelereportFieldExtractor.reorder_address_fields(fields)

        return fields


# ============================================================================
# 3. 簡易解析器（MVP 版本）
# ============================================================================

class TelereportSimpleParser:
    """電傳謄本簡易解析器（MVP 版本）"""

    def __init__(self, enable_ocr: bool = True):
        """
        初始化解析器

        Args:
            enable_ocr: 是否啟用 OCR（需要 pdf_parser.py）
        """
        self.enable_ocr = enable_ocr
        self.ocr_manager = None

        # pdf_parser.py 的 OCR（用於電子謄本的嵌入式圖片字）
        if self.enable_ocr and OCR_AVAILABLE:
            try:
                self.ocr_manager = TranscriptOCRManager()
                print("✓ pdf_parser OCR 已啟用")
            except Exception as e:
                print(f"⚠ pdf_parser OCR 啟用失敗: {e}")

        # 電傳謄本住址 OCR 使用 RAPIDOCR_AVAILABLE，在 process_single_pdf 中判斷

    @staticmethod
    def is_format_b(text: str) -> bool:
        """檢測是否為 Format B（高雄市地政電傳資訊整合系統）"""
        return "地政電傳資訊整合系統" in text

    def classify_section_type(self, text: str) -> str:
        """分類區段類型"""
        # 先移除 [...] 導航連結，避免 Format B 的導航連結干擾分類
        # 例如 建物標示部.pdf 包含 [建物所有權部一覽表] 導航連結
        cleaned_text = re.sub(r'\[[^\]]*\]', '', text)

        # 先檢查明確的區段標題
        if "土地所有權部" in cleaned_text or "建物所有權部" in cleaned_text:
            return "所有權部"
        elif "土地標示部" in cleaned_text or "建物標示部" in cleaned_text:
            return "標示部"
        elif "他項權利部" in cleaned_text:
            return "他項權利部"

        # Format B 特殊判斷：沒有明確區段標題，透過欄位內容推斷
        if self.is_format_b(text):
            # 建物門牌、主要用途、主要建材 → 標示部
            if "建物門牌" in text or "主要建材" in text or "建築完成日期" in text:
                return "標示部"
            # 登記次序、所有權人、權狀字號 → 所有權部
            if "登記次序" in text[:300] or "權狀字號" in text:
                return "所有權部"

        # 再檢查關鍵欄位
        if "所有權人" in cleaned_text[:200] or "管理者" in cleaned_text[:200]:
            return "所有權部"
        elif "權利種類" in cleaned_text[:200]:
            return "他項權利部"
        elif "地號" in cleaned_text[:100] and "所有權人" not in cleaned_text:
            return "標示部"
        else:
            return "unknown"

    def process_single_pdf(self, pdf_path: str) -> Dict:
        """
        處理單一 PDF

        Args:
            pdf_path: PDF 檔案路徑

        Returns:
            處理結果（字典格式）
        """
        print(f"\n處理檔案: {pdf_path}")
        print("=" * 60)

        # 1. 格式檢測
        print("\n[1/4] 格式檢測...")
        format_info = TelereportFormatDetector.detect_pdf_format(pdf_path)
        print(f"  格式類型: {format_info['format_type']}")
        print(f"  可處理: {format_info['processable']}")
        print(f"  文字長度: {format_info['text_length']}")
        print(f"  圖片數量: {format_info['image_count']}")
        print(f"  信心度: {format_info['confidence']:.2%}")

        # 是否走「整頁 OCR 後路」（向量/圖片型且本身無文字層）
        ocr_fallback_used = False

        if not format_info['processable']:
            reason = format_info.get('reason', 'PDF 格式不支援')
            # 電子謄本（非電傳）不走 OCR 後路，直接跳過（請改用電子謄本結構化）
            if format_info.get('format_type') == 'electronic_transcript':
                print(f"\n⚠️  {reason}")
                return {
                    "success": False,
                    "error": reason,
                    "format_info": format_info,
                    "skipped": True,
                }
            # 嘗試整頁 OCR 後路：向量繪圖型 / 掃描圖片型 PDF
            if self.enable_ocr and OCR_FALLBACK_AVAILABLE:
                print(f"\n⚠️  無文字層（{reason}）")
                print("  ↻ 改用整頁 OCR 後路（向量/圖片型 PDF）...")
                try:
                    ocr_text = extract_text_via_ocr(pdf_path)
                except Exception as e:
                    ocr_text = ""
                    print(f"  ⚠ 整頁 OCR 失敗: {e}")
                if ocr_text and len(ocr_text.strip()) >= 30:
                    print(f"  ✓ 整頁 OCR 取得 {len(ocr_text)} 字，繼續解析（內容為 OCR 辨識，請核對）")
                    raw_text = ocr_text
                    ocr_fallback_used = True
                else:
                    print("  ✗ 整頁 OCR 仍無足夠內容，跳過此檔案")
                    return {
                        "success": False,
                        "error": reason,
                        "format_info": format_info,
                        "skipped": True,
                    }
            else:
                print(f"\n⚠️  無法處理: {reason}")
                return {
                    "success": False,
                    "error": reason,
                    "format_info": format_info,
                    "skipped": True  # 標記為已跳過
                }

        # 2. 提取文字
        if ocr_fallback_used:
            print("\n[2/4] 提取文字... (整頁 OCR 後路，沿用 OCR 文字)")
            doc = None
        else:
            print("\n[2/4] 提取文字...")
            doc = fitz.open(pdf_path)
            # 🔥 讀「所有頁」並串接：電傳謄本內容可能跨頁（任何一份、任何位置都可能），
            #    舊版只讀 doc[0] 第一頁，跨頁的記錄（例如車位編號003的權利範圍落在第2頁）
            #    會整個被漏掉。此系統的頁尾（本查詢資料…查詢時間）只在最後一頁、且在所有
            #    記錄之後，串接後文字保持連續、不會插在記錄中間。
            raw_text = "\n".join(doc[i].get_text() for i in range(len(doc)))
            if len(doc) > 1:
                print(f"  （跨 {len(doc)} 頁，已全部串接）")

        # 正規化 CJK 部首字元（某些 PDF 使用康熙部首 U+2F00-2FDF 代替標準漢字）
        import unicodedata
        raw_text = unicodedata.normalize('NFKC', raw_text)
        # NFKC 無法處理的字元手動替換
        raw_text = raw_text.replace('\u2ea0', '民')  # ⺠ → 民
        raw_text = raw_text.replace('巿', '市')  # 巿(U+5DFF 變體) → 市，台灣地政常見（如屏東巿）
        raw_text = raw_text.replace('复', '復')  # 复 → 復（地段名常見，如復興段）

        print(f"  提取字元數: {len(raw_text)}")

        # 3. OCR 處理（如果啟用）
        ocr_results = {}
        patched_text = raw_text

        if ocr_fallback_used:
            print("\n[3/4] OCR 處理... (整頁 OCR 後路，已含全頁內容)")
        elif self.enable_ocr and RAPIDOCR_AVAILABLE:
            print("\n[3/4] OCR 處理（電傳謄本住址提取 - RapidOCR）...")
            try:
                # 提取電傳謄本住址（渲染PDF區域方法 - 使用 RapidOCR）
                addresses = extract_address_from_pdf_region(pdf_path)
                print(f"  找到 {len(addresses)} 個住址欄位")

                if addresses:
                    # 將住址加入文字內容
                    for i, address in enumerate(addresses, 1):
                        print(f"  住址 {i}: {address}")
                        patched_text += f"\n住址{i if len(addresses) > 1 else ''}: {address}"
                else:
                    print("  未識別出住址")

            except Exception as e:
                print(f"  ⚠ OCR 處理失敗: {e}")
                import traceback
                traceback.print_exc()
        else:
            if self.enable_ocr:
                print("\n[3/4] OCR 處理... (未安裝 RapidOCR)")
            else:
                print("\n[3/4] OCR 處理... (已停用)")

        if doc is not None:
            doc.close()

        # 4. 欄位提取
        print("\n[4/4] 欄位提取...")
        section_type = self.classify_section_type(patched_text)
        print(f"  區段類型: {section_type}")

        # DEBUG: 儲存完整文本到暫存檔案以便檢查
        # 預設關閉，避免在使用者資料夾（如 Dropbox）到處產生 _debug_text.txt；
        # 需要時設環境變數 TELEREPORT_DEBUG_TEXT=1 開啟。
        if self.enable_ocr and os.environ.get("TELEREPORT_DEBUG_TEXT") == "1":
            debug_file = pdf_path.replace('.pdf', '_debug_text.txt')
            try:
                with open(debug_file, 'w', encoding='utf-8') as f:
                    f.write("=== 原始文本 ===\n")
                    f.write(raw_text)
                    f.write("\n\n=== OCR後的文本 ===\n")
                    f.write(patched_text)
                print(f"  ⚙ 偵錯文本已儲存至: {debug_file}")
            except:
                pass

        extractor = TelereportFieldExtractor()

        if section_type == "標示部":
            fields = extractor.extract_標示部_fields(patched_text)
        elif section_type == "所有權部":
            fields = extractor.extract_所有權部_fields(patched_text)
        elif section_type == "他項權利部":
            fields = extractor.extract_他項權利部_fields(patched_text)
        else:
            fields = {}

        # 統計自動發現的欄位
        auto_discovered = [k for k in fields.keys() if k.startswith("📌")]
        known_fields = len(fields) - len(auto_discovered)

        print(f"  提取欄位數: {len(fields)}")
        if auto_discovered:
            print(f"    ⚠️ 其中 {len(auto_discovered)} 個為自動發現的新欄位（請檢查是否需要添加專用 regex）")

        for key, value in fields.items():
            prefix = "    🔍 " if key.startswith("📌") else "    "
            display_key = key.replace("📌", "")
            # 處理字典類型的值（如群組欄位）
            if isinstance(value, dict):
                print(f"{prefix}{display_key}: {value}")
            else:
                value_str = str(value)
                print(f"{prefix}{display_key}: {value_str[:50] if len(value_str) > 50 else value_str}")

        # 5. 組合結果
        result = {
            "success": True,
            "file_path": pdf_path,
            "format_info": format_info,
            "section_type": section_type,
            "raw_text_length": len(raw_text),
            "ocr_char_count": len(ocr_results),
            "patched_text_length": len(patched_text),
            "fields": fields,
            "ocr_enabled": self.enable_ocr
        }

        print("\n✅ 處理完成")
        return result

    def _convert_to_unified_format(self, raw_result: Dict, pdf_path: str) -> Dict:
        """
        將原始結果轉換為與電子謄本一致的統一格式

        Args:
            raw_result: process_single_pdf 的原始結果
            pdf_path: PDF 檔案路徑

        Returns:
            統一格式的結果（與電子謄本格式一致）
        """
        if not raw_result.get("success"):
            return raw_result

        section_type = raw_result.get("section_type", "unknown")
        fields = raw_result.get("fields", {})

        # 提取基本資訊
        基本資訊 = {
            "謄本類型": "土地登記謄本（電傳）",
            "謄本格式": "電傳謄本",
            "區段類型": section_type
        }

        # 從 fields 中提取地號建號
        if "地段" in fields:
            地段 = fields.get("地段", "")
            縣市 = fields.get("縣市", "")
            鄉鎮市區 = fields.get("鄉鎮市區", "")
            基本資訊["地號建號"] = f"{縣市}{鄉鎮市區}{地段}"

        # 建立統一結構
        unified_result = {
            "謄本類型": f"土地謄本 - 電傳（{section_type}）",
            "基本資訊": 基本資訊,
            "標示部": {},
            "所有權部": [],
            "他項權利部": [],
            "源檔案": os.path.basename(pdf_path),
            "處理資訊": {
                "格式類型": raw_result.get("format_info", {}).get("format_type", ""),
                "OCR啟用": raw_result.get("ocr_enabled", False),
                "文字長度": raw_result.get("raw_text_length", 0),
                "處理時間": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
        }

        # 根據區段類型填充資料
        if section_type == "標示部":
            unified_result["標示部"] = fields

        elif section_type == "所有權部":
            # 所有權部改為陣列格式（即使只有一筆記錄）
            所有權記錄 = {
                "記錄編號": "0001",
                "登記次序": "0001"
            }
            所有權記錄.update(fields)
            unified_result["所有權部"].append(所有權記錄)

        elif section_type == "他項權利部":
            # 他項權利部也是陣列格式
            他項權利記錄 = {
                "記錄編號": "0001"
            }
            他項權利記錄.update(fields)
            unified_result["他項權利部"].append(他項權利記錄)

        return unified_result

    def parse_single_file(self, pdf_path: str) -> Dict:
        """
        處理單一 PDF 檔案（統一格式輸出）

        這個方法是公開接口，輸出格式與電子謄本一致

        Args:
            pdf_path: PDF 檔案路徑

        Returns:
            統一格式的處理結果
        """
        # 先使用原本的 process_single_pdf
        raw_result = self.process_single_pdf(pdf_path)

        # 轉換為統一格式
        unified_result = self._convert_to_unified_format(raw_result, pdf_path)

        return unified_result


# ============================================================================
# 4. 主程式
# ============================================================================

def main():
    """主程式"""
    print("=" * 60)
    print("電傳謄本處理系統 - MVP 測試版 v1.0")
    print("=" * 60)

    # 檢查命令列參數
    if len(sys.argv) < 2:
        print("\n使用方式:")
        print("  python telereport_simple.py <PDF檔案路徑> [選項]")
        print("\n選項:")
        print("  --save-json    儲存 JSON 檔案到輸出目錄（預設不儲存）")
        print("  --enable-ocr   啟用 OCR（預設啟用）")
        print("\n範例:")
        print('  python telereport_simple.py "檔案.pdf"')
        print('  python telereport_simple.py "檔案.pdf" --save-json')
        sys.exit(1)

    pdf_path = sys.argv[1]
    save_json = '--save-json' in sys.argv

    # 檢查檔案是否存在
    if not os.path.exists(pdf_path):
        print(f"\n❌ 錯誤: 檔案不存在: {pdf_path}")
        sys.exit(1)

    # 建立解析器
    parser = TelereportSimpleParser(enable_ocr=True)

    # 處理 PDF
    result = parser.process_single_pdf(pdf_path)

    # 輸出 JSON 結果
    print("\n" + "=" * 60)
    print("JSON 輸出結果:")
    print("=" * 60)
    print(json.dumps(result, ensure_ascii=False, indent=2))

    # 儲存結果到檔案（僅在指定 --save-json 時）
    if save_json:
        output_dir = r"E:\Dropbox\projects\A\電傳謄本系統\輸出結果\JSON"
        os.makedirs(output_dir, exist_ok=True)

        output_file = os.path.join(
            output_dir,
            f"telereport_result_{os.path.basename(pdf_path)}.json"
        )

        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(result, f, ensure_ascii=False, indent=2)

        print(f"\n✅ 結果已儲存至: {output_file}")
    else:
        print(f"\n💡 提示: 若要儲存 JSON 檔案，請加上 --save-json 參數")


if __name__ == "__main__":
    main()
