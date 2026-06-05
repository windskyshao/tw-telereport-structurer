# -*- coding: utf-8 -*-
"""
電傳謄本 — 整頁 OCR 後路（向量繪圖型 / 掃描圖片型 PDF）
=====================================================

有些電傳 PDF 的內容是用「向量線條畫出來的字」或「掃描圖片」，沒有可擷取的文字層，
原本的文字解析會整檔跳過。本模組把整頁渲染成高解析點陣圖、用 RapidOCR 辨識，
再做「標籤糾錯」（把 OCR 打錯的欄位標籤校正回標準名稱，例如「層次面→層次面積」、
「權利圍→權利範圍」），讓 telereport_simple 既有的正則欄位解析能照常運作。

⚠ OCR 必然有誤差，謄本屬重要資料，使用端應提醒使用者核對。
"""
import os
import unicodedata

# 與 telereport_simple 共用：RapidOCR 是否可用、是否有 fitz
try:
    import fitz  # PyMuPDF
    _FITZ_OK = True
except Exception:
    _FITZ_OK = False

try:
    from rapidocr_onnxruntime import RapidOCR
    _RAPIDOCR_OK = True
except Exception:
    _RAPIDOCR_OK = False

# 簡轉繁（RapidOCR 偶爾輸出簡體字）。pdf_parser 內建轉換不完整（漏 额/债/价…），
# 此處補一份聚焦謄本詞彙的對照表；只收「一對一、不致誤判」者。
try:
    from pdf_parser import convert_to_traditional as _pp_to_trad
except Exception:
    def _pp_to_trad(s):
        return s

# 補充簡→繁（標籤關鍵字、銀行名、常見地址/法律用字）
_S2T = {
    '额': '額', '债': '債', '权': '權', '范': '範', '围': '圍', '类': '類', '证': '證',
    '记': '記', '总': '總', '价': '價', '现': '現', '单': '單', '团': '團', '区': '區',
    '关': '關', '应': '應', '续': '續', '费': '費', '计': '計', '资': '資', '产': '產',
    '实': '實', '备': '備', '转': '轉', '国': '國', '银': '銀', '汇': '匯', '历': '歷',
    '双': '雙', '营': '營', '处': '處', '让': '讓', '楼': '樓', '别': '別', '户': '戶',
    '长': '長', '门': '門', '间': '間', '称': '稱', '个': '個', '业': '業', '还': '還',
    '图': '圖', '标': '標', '买': '買', '卖': '賣', '学': '學', '际': '際', '钱': '錢',
    '铁': '鐵', '万': '萬', '与': '與', '华': '華', '丰': '豐', '库': '庫', '阳': '陽',
    '阴': '陰', '镇': '鎮', '锁': '鎖', '链': '鏈', '销': '銷', '帐': '帳', '账': '賬',
    '层': '層', '础': '礎', '筑': '築', '滩': '灘', '湾': '灣', '韩': '韓',
    '冯': '馮', '罗': '羅', '苏': '蘇', '张': '張', '刘': '劉', '陈': '陳', '杨': '楊',
    '赵': '趙', '郑': '鄭', '吕': '呂', '孙': '孫', '卢': '盧', '萧': '蕭', '谢': '謝',
    '邓': '鄧', '许': '許', '庄': '莊', '龙': '龍', '严': '嚴', '顾': '顧', '贾': '賈',
    '复': '復',  # 地段名常見（復興）；謄本情境多為「復」而非「複」
}


def _to_trad(s):
    s = _pp_to_trad(s)
    if not s:
        return s
    return ''.join(_S2T.get(ch, ch) for ch in s)

OCR_FALLBACK_AVAILABLE = _FITZ_OK and _RAPIDOCR_OK

# RapidOCR 載入模型較慢，整個程序共用一個實例
_OCR_ENGINE = None


def _get_engine():
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


# ----------------------------------------------------------------------
# 標準欄位標籤（用於 OCR 標籤糾錯的模糊比對基準）
# ----------------------------------------------------------------------
STANDARD_LABELS = [
    # 共通
    "縣市", "鄉鎮市區", "地段", "地號", "建號", "登記日期", "登記原因", "原因發生日期",
    "其他登記事項", "查詢時間",
    # 標示部（土地）
    "面積", "地目", "使用分區", "使用地類別", "公告土地現值", "公告現值年月",
    "公告地價年月", "公告地價", "地價備註事項", "地上建物建號", "當期申報地價",
    "當期申報地價年月", "前次移轉現值年月", "前次移轉現值地價", "歷次取得權利範圍",
    # 標示部（建物）
    "建物門牌", "建物坐落地號", "主要用途", "主要建材", "層數", "總面積", "建築完成日期",
    "層次", "層次面積", "附屬建物用途", "共有部分", "使用執照字號", "建築基地地號",
    "建築基地權利範圍",
    # 所有權部
    "所有權人", "統一編號", "所有權人統一編號", "管理者", "管理者統一編號", "管理者住址",
    "權利範圍", "登記次序", "權狀字號", "住址",
    # 他項權利部
    "權利種類", "收件年期", "字號", "收件字號", "權利人", "權利人姓名", "權利人統一編號",
    "債權額比例", "擔保債權總金額", "擔保債權種類及範圍", "擔保債權確定期日", "清償日期",
    "利息(率)或地租", "遲延利息(率)", "違約金", "權利標的", "標的登記次序", "設定權利範圍",
    "證明書字號", "共同擔保地號", "共同擔保建號", "他項登記次序", "義務人", "設定義務人",
]
_STD_SET = set(STANDARD_LABELS)

# 整段文字的直接替換（常見且安全的 OCR 錯字）
_DIRECT_FIX = {
    "腾本": "謄本",
    "謄夲": "謄本",
    "部份": "部分",
}

# 單行精確對應（OCR 常把這些標籤縮短；只列「夠獨特、不致誤判」者）
_EXACT_LINE_FIX = {
    "面": "面積",
    "層次面": "層次面積",
    "權利圍": "權利範圍",
    "設定權利圍": "設定權利範圍",
    "附建物用途": "附屬建物用途",
    "附建物": "附屬建物用途",
    "共有部份": "共有部分",
}


def _lev(a: str, b: str) -> int:
    """Levenshtein 編輯距離（小字串，純 Python 足夠）。"""
    if a == b:
        return 0
    la, lb = len(a), len(b)
    if la == 0:
        return lb
    if lb == 0:
        return la
    prev = list(range(lb + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[lb]


def _is_subsequence(sub: str, full: str) -> bool:
    """sub 是否為 full 的子序列（字元順序保留、可中間略過）。"""
    it = iter(full)
    return all(ch in it for ch in sub)


def _normalize_label_line(line: str) -> str:
    """把單行（疑似欄位標籤）校正回標準標籤；非標籤行原樣回傳。

    OCR 對複雜字（擔、債、範、屬…）常「掉字」，使得辨識結果是標準標籤的「子序列」。
    因此先試精確/查表，再試子序列比對，最後才用編輯距離。"""
    s = line.strip()
    if not s:
        return line
    if s in _STD_SET:
        return s
    if s in _EXACT_LINE_FIX:
        return _EXACT_LINE_FIX[s]
    # 含 ASCII 數字者多半是「值」（面積、日期、統編…），不當標籤校正
    if any(ch.isdigit() for ch in s):
        return line
    if len(s) > 9:  # 標籤通常不長
        return line

    # (1) 子序列比對：OCR 掉字後仍是標準標籤的子序列，挑「掉最少字」且唯一者
    sub_hits = []
    for lab in STANDARD_LABELS:
        if 4 <= len(s) < len(lab) and len(lab) - len(s) <= 3 and _is_subsequence(s, lab):
            sub_hits.append(lab)
    if sub_hits:
        sub_hits.sort(key=lambda L: len(L) - len(s))  # 掉字最少的優先
        # 僅在「掉字數」最小者唯一時才採用，避免誤判
        fewest = len(sub_hits[0]) - len(s)
        cands = [L for L in sub_hits if len(L) - len(s) == fewest]
        if len(cands) == 1:
            return cands[0]

    # (2) 編輯距離備援。OCR 也常「替換」字（擔→携），故首字不一定相同；
    #     長標籤（≥5 字）的近距離匹配很可靠，放寬首字限制。
    best, best_d = None, 99
    for lab in STANDARD_LABELS:
        d = _lev(s, lab)
        thr = max(1, len(lab) // 3)
        ok_guard = (s[0] == lab[0]) or (d <= 1) or (len(lab) >= 5 and d <= 2)
        if d <= thr and d < best_d and ok_guard:
            best, best_d = lab, d
    if best is not None and best_d <= 2:
        return best
    return line


def _correct_ocr_text(lines):
    """把 OCR 行清單做標籤糾錯，組成可供既有解析器使用的文字。"""
    out = []
    for ln in lines:
        ln = unicodedata.normalize('NFKC', ln)
        ln = ln.replace('⺠', '民')
        ln = ln.replace('巿', '市')  # 巿(U+5DFF 變體) → 市
        ln = _to_trad(ln)  # 簡轉繁，讓標籤能以繁體標準名比對
        for bad, good in _DIRECT_FIX.items():
            ln = ln.replace(bad, good)
        out.append(_normalize_label_line(ln))
    return "\n".join(out)


def ocr_pdf_lines(pdf_path: str, scale: float = 3.0):
    """整頁渲染所有頁 → RapidOCR，回傳辨識到的文字行清單（依版面順序）。"""
    if not OCR_FALLBACK_AVAILABLE:
        return []
    import io
    import numpy as np
    from PIL import Image

    engine = _get_engine()
    lines = []
    doc = fitz.open(pdf_path)
    try:
        mat = fitz.Matrix(scale, scale)
        for page in doc:
            pix = page.get_pixmap(matrix=mat, alpha=False)
            img = np.array(Image.open(io.BytesIO(pix.tobytes('png'))).convert('RGB'))
            res, _ = engine(img)
            if res:
                for item in res:
                    # RapidOCR item: [box, text, score]
                    text = item[1] if len(item) > 1 else ""
                    if text and text.strip():
                        lines.append(text.strip())
    finally:
        doc.close()
    return lines


# 同一檔在「分組」與「合併」兩階段會各解析一次，OCR 很慢，用路徑+修改時間做快取
_OCR_TEXT_CACHE = {}


def extract_text_via_ocr(pdf_path: str, scale: float = 3.0) -> str:
    """向量/圖片型電傳 PDF → 整頁 OCR → 標籤糾錯後的文字（供既有欄位解析使用）。"""
    try:
        key = (os.path.abspath(pdf_path), os.path.getmtime(pdf_path), scale)
    except OSError:
        key = None
    if key is not None and key in _OCR_TEXT_CACHE:
        return _OCR_TEXT_CACHE[key]
    lines = ocr_pdf_lines(pdf_path, scale=scale)
    text = _correct_ocr_text(lines) if lines else ""
    if key is not None:
        _OCR_TEXT_CACHE[key] = text
    return text
