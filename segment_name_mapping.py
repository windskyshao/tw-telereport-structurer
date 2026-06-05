"""
高雄市地段名稱補全映射表

用於補全 PDF 中因圖片字符而無法識別的地段名稱
資料來源：https://gisdawh.kcg.gov.tw/landsect/
"""

# 地段代碼對應完整地段名稱
# 格式：{段碼: 完整地段名稱}
SEGMENT_CODE_TO_NAME = {
    # 大寮區
    "1700": "磚子磘段",
    "1701": "磚子磘段一小段",
    "1702": "磚子磘段二小段",

    # 左營區
    "0216": "廍後段",

    # 小港區
    "1222": "廍中段",
    "1258": "廍中段一小段",
    "1233": "厦莊段",
    "1267": "厦莊段一小段",

    # 鳳山區
    "1407": "廍道爺段",
    "1408": "廍道爺段下菜園小段",

    # 鳥松區
    "2204": "脚崎子段",
    "2205": "脚崎子段一小段",
    "2206": "大脚腿段",
    "2207": "大脚腿段一小段",
    "2208": "坔埔段",
    "2209": "坔埔段一小段",

    # 岡山區
    "2314": "拕子段",
    "2315": "拕子段一小段",
    "2316": "拕子段二小段",
    "2317": "拕子段三小段",
    "2318": "拕子段四小段",

    # 橋頭區
    "2411": "塩頂田段",
    "2412": "塩頂田段一小段",

    # 彌陀區
    "3206": "塩港段",

    # 旗山區
    "3409": "磱碡坑段",
    "3410": "磱碡坑段一小段",
    "3411": "磱碡坑段二小段",
    "3412": "磱碡坑段三小段",
    "3428": "廍半段",

    # 六龜區
    "3620": "菓花段",

    # 杉林區
    "3804": "犂十張段",
    "3805": "犂十張段一小段",
    "3806": "犂十張段二小段",

    # 內門區
    "3908": "脚帛寮段",
    "3909": "脚帛寮段一小段",
}

# 不完整地段名稱對應完整名稱
# 格式：{不完整名稱: 完整地段名稱}
# 用於當無法取得段碼時的備用匹配
INCOMPLETE_TO_COMPLETE = {
    # 大寮區
    "磚子段": "磚子磘段",
    "磚子段一小段": "磚子磘段一小段",
    "磚子段二小段": "磚子磘段二小段",

    # 左營區
    "後段": "廍後段",

    # 小港區
    "中段": "廍中段",
    "中段一小段": "廍中段一小段",
    "莊段": "厦莊段",
    "莊段一小段": "厦莊段一小段",

    # 鳳山區
    "道爺段": "廍道爺段",
    "道爺段下菜園小段": "廍道爺段下菜園小段",

    # 鳥松區
    "崎子段": "脚崎子段",
    "崎子段一小段": "脚崎子段一小段",
    "大腿段": "大脚腿段",
    "大腿段一小段": "大脚腿段一小段",
    "埔段": "坔埔段",
    "埔段一小段": "坔埔段一小段",

    # 岡山區
    "子段": "拕子段",
    "子段一小段": "拕子段一小段",
    "子段二小段": "拕子段二小段",
    "子段三小段": "拕子段三小段",
    "子段四小段": "拕子段四小段",

    # 橋頭區
    "頂田段": "塩頂田段",
    "頂田段一小段": "塩頂田段一小段",

    # 彌陀區
    "港段": "塩港段",

    # 旗山區
    "碡坑段": "磱碡坑段",
    "碡坑段一小段": "磱碡坑段一小段",
    "碡坑段二小段": "磱碡坑段二小段",
    "碡坑段三小段": "磱碡坑段三小段",
    "半段": "廍半段",

    # 六龜區
    "花段": "菓花段",

    # 杉林區
    "十張段": "犂十張段",
    "十張段一小段": "犂十張段一小段",
    "十張段二小段": "犂十張段二小段",

    # 內門區
    "帛寮段": "脚帛寮段",
    "帛寮段一小段": "脚帛寮段一小段",
}


def complete_segment_name(segment_name: str, segment_code: str = None, district: str = None) -> str:
    """
    補全地段名稱

    Args:
        segment_name: 從 PDF 提取的地段名稱（可能不完整）
        segment_code: 段碼（如 "1700"）
        district: 行政區名稱（如 "大寮區"）

    Returns:
        完整的地段名稱

    Examples:
        >>> complete_segment_name("磚子段", "1700")
        '磚子磘段'
        >>> complete_segment_name("磚子段", district="大寮區")
        '磚子磘段'
        >>> complete_segment_name("磚子磘段")
        '磚子磘段'
    """
    if not segment_name:
        return segment_name

    # 1. 優先使用段碼查找
    if segment_code and segment_code in SEGMENT_CODE_TO_NAME:
        return SEGMENT_CODE_TO_NAME[segment_code]

    # 2. 使用不完整名稱匹配
    if segment_name in INCOMPLETE_TO_COMPLETE:
        return INCOMPLETE_TO_COMPLETE[segment_name]

    # 3. 檢查是否已經是完整名稱
    if segment_name in SEGMENT_CODE_TO_NAME.values():
        return segment_name

    # 4. 如果都沒有匹配，返回原始名稱
    return segment_name


def extract_segment_code_from_text(text: str) -> str:
    """
    從 PDF 文本中提取段碼

    Args:
        text: PDF 文本內容

    Returns:
        段碼（如 "1700"），如果找不到則返回空字符串
    """
    import re

    # 尋找「地段」或「段號」後面的數字
    patterns = [
        r'地段[：:\s]*\n+\s*(\d{4})\s+',  # 地段: 1700 磚子
        r'段號[：:\s]*\n+\s*(\d{4})\s+',  # 段號: 1700 磚子
    ]

    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1)

    return ""


# 造字/亂碼字元替換表
# PDF 中的造字可能以圖片呈現（提取後遺失）或以亂碼呈現
# 格式：{亂碼或不完整: 正確字元}
GLYPH_REPLACEMENTS = {
    "㕡": "廍",      # 共有部分中常見的亂碼
    "\ue000": "廍",  # PUA 造字區可能的編碼
    "\ue001": "磘",
}

# 地段名稱中「X後段」應為「廍後段」等的全名替換
# 用於非地段欄位中出現的地段名（如建物坐落、共有部分建號、其他登記事項等）
SEGMENT_TEXT_REPLACEMENTS = {}
for _incomplete, _complete in INCOMPLETE_TO_COMPLETE.items():
    if _incomplete != _complete:
        SEGMENT_TEXT_REPLACEMENTS[_incomplete] = _complete


def fix_special_glyphs(text: str, known_segment: str = None) -> str:
    """
    修正文字中的造字/亂碼字元

    當已知正確地段名時，可以更精準地替換。
    例如已知地段為「廍後段」，則文字中所有「後段」都替換為「廍後段」。

    Args:
        text: 要修正的文字
        known_segment: 已知的正確地段名（如「廍後段」）

    Returns:
        修正後的文字
    """
    if not text:
        return text

    result = text

    # 1. 先替換已知的亂碼字元
    for bad, good in GLYPH_REPLACEMENTS.items():
        result = result.replace(bad, good)

    # 2. 如果已知正確地段名，用它來修正不完整的地段名
    if known_segment:
        # 從 INCOMPLETE_TO_COMPLETE 找出對應的不完整名稱
        for incomplete, complete in INCOMPLETE_TO_COMPLETE.items():
            if complete == known_segment and incomplete != complete:
                # 只替換「獨立出現」的不完整地段名（前面不是中文字的情況）
                # 避免誤替換（如「中段」不應替換「集中段」裡的）
                import re
                # 前面是行首、空白、或非中文字元時才替換
                pattern = r'(?<![一-龥])' + re.escape(incomplete)
                result = re.sub(pattern, complete, result)

    return result
