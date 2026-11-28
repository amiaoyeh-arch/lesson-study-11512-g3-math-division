# -*- coding: utf-8 -*-
"""
Build the complete Grade 3 Unit 6 (Division) Jumping Task Lesson Plan (DOCX + MD)
and Printable Student Worksheet (DOCX).
Follows New Taipei City Learning Community (SLC) standard format with soft sky-blue (#DCE6F1) headers,
hanging-indented lists, tab-aligned sub-items, and clean typographic hierarchy.
"""
import os
import re
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = r"E:\2026AI_agent\2026學習共同體課例分享\11512_3年級數學_除法"
OUT_DOC_DIR = os.path.join(BASE_DIR, "02_教案與學習單")
IMG_DIR = os.path.join(BASE_DIR, "03_題目圖檔與視覺素材")
os.makedirs(OUT_DOC_DIR, exist_ok=True)

PRIMARY_COLOR = "DCE6F1"       # 雅緻柔和淺天空藍
HEADER_TEXT_COLOR = RGBColor(26, 54, 93)  # 深邃海軍藍
LIGHT_BG = "F2F5F8"
LIGHT_GREEN_BG = "F0FFF4"
LIGHT_AMBER_BG = "FFFBEB"
LIGHT_PURPLE_BG = "FAF5FF"
DARK_TEXT = RGBColor(45, 55, 72)


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith("shd"):
            tcPr.remove(child)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=90, bottom=90, left=145, right=145):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith("tcMar"):
            tcPr.remove(child)
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def keep_row_with_next(row):
    """Ensure table header rows stay glued to the first data row across page breaks."""
    for cell in row.cells:
        for p in cell.paragraphs:
            p.paragraph_format.keep_with_next = True


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_table_borders(tbl, color="CBD5E0"):
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def format_table(tbl, col_widths, align=WD_TABLE_ALIGNMENT.CENTER, allow_split=False):
    tbl.alignment = align
    set_table_borders(tbl)
    for row in tbl.rows:
        if not allow_split:
            prevent_row_split(row)
        for i, w in enumerate(col_widths):
            row.cells[i].width = Inches(w)
            set_cell_margins(row.cells[i])


def add_table_spacer(doc, pts=8):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(pts)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run("")
    r.font.size = Pt(2)


def _add_run(p, text, font_name="微軟正黑體", font_size=10, bold=False, color_rgb=DARK_TEXT):
    r = p.add_run(text)
    r.font.name = font_name
    r._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    r.font.size = Pt(font_size)
    r.bold = bold
    if color_rgb:
        r.font.color.rgb = color_rgb
    return r


def _add_formatted_body_runs(p, text, font_name="微軟正黑體", font_size=10,
                             base_bold=False, base_color=DARK_TEXT, accent_color=HEADER_TEXT_COLOR):
    """
    Highlight key inline structural markers cleanly (e.g., 【...】, curriculum codes,
    leading 任務 X： / 學生（...）：) without disrupting readability.
    """
    if base_bold:
        _add_run(p, text, font_name, font_size, True, base_color)
        return

    # Match bold-worthy tokens at start or inline: 【...】 or curriculum codes
    pattern = re.compile(
        r"(【[^】]+】|^(?:任務\s*\d+(?:（[^）]+）)?|學生（[^）]+）|（[一二三四五六]）[^：\n]+)：?|^(?:[nrd]-II-\d+|[NR]-\d+-\d+|數-E-[A-C]\d)\b)"
    )
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            _add_run(p, text[pos:m.start()], font_name, font_size, False, base_color)
        _add_run(p, m.group(0), font_name, font_size, True, accent_color)
        pos = m.end()
    if pos < len(text):
        _add_run(p, text[pos:], font_name, font_size, False, base_color)


def set_cell_text(cell, text, bold=False, font_name="微軟正黑體", font_size=10,
                  color_rgb=DARK_TEXT, align=WD_ALIGN_PARAGRAPH.LEFT,
                  structured=True, preserve_blank_lines=False):
    """
    Render text inside a table cell with proper hanging indentation for all
    numbered lists, bullets, and nested sub-items, matching professional Word typography.
    """
    cell.text = ""
    raw_lines = text.split("\n")

    # Optionally collapse blank lines (used in Lesson Plan so section headers use space_before)
    lines = []
    for idx, line in enumerate(raw_lines):
        if not preserve_blank_lines and line.strip() == "":
            continue
        lines.append(line)

    if not lines:
        lines = [""]

    in_level1_list = False
    has_sub_bullet = False

    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.line_spacing = 1.35

        if not structured or align == WD_ALIGN_PARAGRAPH.CENTER:
            pf.space_before = Pt(2)
            pf.space_after = Pt(2)
            _add_run(p, line, font_name, font_size, bold, color_rgb)
            continue

        # Blank writing lines (e.g. Worksheet answer space)
        if line.strip() == "":
            pf.space_before = Pt(2)
            pf.space_after = Pt(4)
            _add_run(p, "", font_name, font_size, False, color_rgb)
            continue

        # Detect nested Level 3 items: ①②③④⑤ or (1)(2)
        m_l3 = re.match(r"^\s{2,}([①②③④⑤]|\(\d+\))\s+(.*)$", line)
        # Detect Level 2 sub-bullets: "  - " or "   - "
        m_l2 = re.match(r"^\s{1,4}[-–]\s+(.*)$", line)
        # Detect Level 1 numbered list: "1. ", "2. "
        m_l1_num = re.match(r"^(\d+\.)\s+(.*)$", line)
        # Detect Level 1 bullet list: "• "
        m_l1_bul = re.match(r"^(•)\s+(.*)$", line)
        # Detect continuation indented lines in worksheet (3 spaces + text, not bullet)
        m_cont = re.match(r"^\s{2,}(\S.*)$", line)
        # Detect standalone section heading like 【對應學習內容】 or （一）...
        m_heading = re.match(r"^(【[^】]+】|（[一二三四五六]）[^：\n]+：?)$", line.strip())

        if m_l3:
            marker, body = m_l3.group(1), m_l3.group(2)
            indent_in = 0.70 if has_sub_bullet else 0.48
            hang_in = 0.24
            pf.left_indent = Inches(indent_in)
            pf.first_line_indent = Inches(-hang_in)
            pf.tab_stops.add_tab_stop(Inches(indent_in))
            pf.space_before = Pt(1.5)
            pf.space_after = Pt(3)
            _add_run(p, f"{marker}\t", font_name, font_size, False, color_rgb)
            _add_formatted_body_runs(p, body, font_name, font_size, bold, color_rgb)

        elif m_l2:
            body = m_l2.group(1)
            has_sub_bullet = True
            pf.left_indent = Inches(0.46)
            pf.first_line_indent = Inches(-0.18)
            pf.tab_stops.add_tab_stop(Inches(0.46))
            pf.space_before = Pt(1.5)
            pf.space_after = Pt(3)
            _add_run(p, "–\t", font_name, font_size, False, color_rgb)
            _add_formatted_body_runs(p, body, font_name, font_size, bold, color_rgb)

        elif m_l1_num:
            marker, body = m_l1_num.group(1), m_l1_num.group(2)
            in_level1_list = True
            has_sub_bullet = False
            pf.left_indent = Inches(0.24)
            pf.first_line_indent = Inches(-0.24)
            pf.tab_stops.add_tab_stop(Inches(0.24))
            pf.space_before = Pt(2.5)
            pf.space_after = Pt(4)
            _add_run(p, f"{marker}\t", font_name, font_size, bold, color_rgb)
            _add_formatted_body_runs(p, body, font_name, font_size, bold, color_rgb)

        elif m_l1_bul:
            marker, body = m_l1_bul.group(1), m_l1_bul.group(2)
            in_level1_list = True
            has_sub_bullet = False
            pf.left_indent = Inches(0.20)
            pf.first_line_indent = Inches(-0.20)
            pf.tab_stops.add_tab_stop(Inches(0.20))
            pf.space_before = Pt(2.5)
            pf.space_after = Pt(4)
            _add_run(p, f"{marker}\t", font_name, font_size, bold, color_rgb)
            _add_formatted_body_runs(p, body, font_name, font_size, bold, color_rgb)

        elif m_cont and in_level1_list:
            body = m_cont.group(1)
            pf.left_indent = Inches(0.24)
            pf.first_line_indent = Inches(0)
            pf.space_before = Pt(1.5)
            pf.space_after = Pt(3.5)
            _add_formatted_body_runs(p, body, font_name, font_size, bold, color_rgb)

        elif m_heading:
            in_level1_list = False
            has_sub_bullet = False
            pf.left_indent = Inches(0)
            pf.first_line_indent = Inches(0)
            pf.space_before = Pt(6 if i > 0 else 2)
            pf.space_after = Pt(3.5)
            pf.keep_with_next = True
            _add_run(p, line.strip(), font_name, font_size, True, HEADER_TEXT_COLOR)

        else:
            in_level1_list = False
            has_sub_bullet = False
            pf.left_indent = Inches(0)
            pf.first_line_indent = Inches(0)
            pf.space_before = Pt(2)
            pf.space_after = Pt(3.5)
            _add_formatted_body_runs(p, line, font_name, font_size, bold, color_rgb)


def get_lesson_data():
    return {
        "school": "學習共同體公開課",
        "grade": "國民小學三年級",
        "date": "115年12月（第六單元學習後統整課）",
        "subject": "數學領域",
        "teacher": "三年級數學共備團隊",
        "partners": "學習共同體備課社群",
        "unit_name": "第六單元：除法 —《神秘的餅乾罐》單元統整 Jumping Task",
        "version": "108課綱（適用康軒、翰林、南一版三年級第六單元「除法」單元學習後）",
        "philosophy": (
            "1. 學習共同體哲學（佐藤學）：課堂不是教師單向講述除法規則的場所，而是讓每位孩子在「安心傾聽、互相借力、伸展跳躍」的潤澤環境中，經歷真實的數學思考與認知衝突。\n"
            "2. 以學生為中心的「四學」結構化教學策略：將 40 分鐘課堂精密劃分為「學生自學（7分）→ 組內共學（13分）→ 組間互學（13分）→ 教師導學（7分）」。先透過低門檻（Low Floor）暖身題讓全班保有成功起點，再藉由組內與組間合作突破高天花板（High Ceiling）的逆向除法結構謎題。\n"
            "3. 從「算對除法」跳躍至「看懂除法結構」：一般單元練習只要求「已知被除數與除數，求商與餘數」；本課例設計逆向建構與雙條件限制的 Jumping Task，引導三年級學生運用乘除互逆與餘數守恆進行推理，發現數字背後的規律之美。"
        ),
        "competencies": [
            ("A2 系統思考與解決問題",
             "數-E-A2：具備基本的算術操作能力、並能指認基本的形體與相對關係，在日常生活情境中，用數學表述與解決問題。"),
            ("B1 符號運用與溝通表達",
             "數-E-B1：具備日常語言與數字及算術符號之間的轉換能力，並能熟練操作日常使用之度量衡及時間，認識日常經驗中的幾何形體，並能以符號表示公式。"),
            ("C2 人際關係與團隊合作",
             "數-E-C2：具備樂於與他人分享解題過程的素養。")
        ],
        "learning_performance": (
            "• n-II-3：理解除法的意義，能做計算與估算，並能應用於日常解題。\n"
            "• n-II-5：在具體情境中，解決兩步驟應用問題。\n"
            "• r-II-1：理解乘除互逆，並能應用與解題。"
        ),
        "learning_content_goals": (
            "【對應學習內容】\n"
            "• N-3-4 除法：除法的意義與應用。基於 N-2-9 之學習，透過幾個一數的解題方法，理解如何用乘法解決除法問題。熟練十十乘法範圍的除法，做為估商的基礎。（備註：處理整除與有餘數情境，乘除並陳察覺差異）\n"
            "• N-3-5 除以一位數：除法直式計算。教師用位值的概念說明直式計算的合理性。被除數為二、三位數。（備註：須處理被除數有 0 或商為 0 之概念延伸）\n"
            "• R-3-1 乘法與除法的關係：乘除互逆。應用於驗算與解題。\n\n"
            "【本節課具體學習目標】\n"
            "1. 能透過除法與餘數概念，判斷並說明「餘數必須小於除數」的合理性。\n"
            "2. 能運用「乘除互逆（被除數＝除數×商＋餘數）」與列表推理策略，在雙重餘數條件下找出符合範圍的所有可能解（3 與 27）。\n"
            "3. 能發現除數 8 與 4 的包含關係，解釋為何改裝成每 4 片一盒時餘數仍保持 3 片，並能遷移推算出 100 以內的規律（每次增加 24）。\n"
            "4. 能在四學歷程中專注傾聽同伴想法，並用數學語言或圖示向同學說明自己的解題邏輯。"
        ),
        "structure_analysis": (
            "本任務包含兩層階梯結構：\n"
            "• 【低門檻暖身題】：29 片餅乾每 6 片裝 1 盒，求最多裝幾盒、剩幾片（29÷6＝4…5），並辨析妙妙「剩下 8 片沒關係」的迷思（8＞6，還可再裝 1 盒）。此題緊扣 N-3-4 餘數小於除數的核心。\n"
            "• 【跳躍任務《神秘餅乾罐》】：總數不到 50 片，每 6 片一盒剩 3 片（N÷6＝□…3），每 8 片一盒也剩 3 片（N÷8＝△…3）。\n"
            "  - 認知衝突 1（商為 0 的邊界）：除數×0＋3＝3（片）到底算不算？引導學生思辨數學算式（3÷6＝0…3）與情境意義。\n"
            "  - 多元解法光譜：① 猜測直式試除法（C 咖可用）；② 雙序列列表配對法（6 的倍數+3 與 8 的倍數+3）；③ 乘除互逆檢驗法（從 8×商+3 檢驗 ÷6）；④ 結構對齊法（先拿走 3 片，找同時能被 6 和 8 裝完的 24，再加回 3 得 27）。\n"
            "  - 高天花板延伸：改每 4 片一盒仍剩 3 片（因 8＝4×2，整盒部分完美拆裝）；100 以內神秘數字為 3、27、51、75、99（每間隔 24 出現一次，而非 6×8＝48）。"
        ),
        "struggles_findings": (
            "1. 迷思一（餘數大於除數無感）：只會背九九乘法算 6×3＝18 剩 11，未檢查餘數是否比除數小。\n"
            "2. 迷思二（逆向列式卡關）：習慣由左到右做除法，遇到「不知總數是多少」的逆向謎題容易呆住不知如何下筆。\n"
            "3. 迷思三（遺漏 3 片或 51 片）：找到 27 就以為結束，未系統性檢查商＝0 的「3」；或在進階題直接把 27＋48＝75，遺漏中間的 51（因為 24 就能同時被 6 和 8 整除）。"
        ),
        "special_students": (
            "• 異質分組配置：採 4 人小組（A 咖高成就、B1/B2 中等、C 咖需鷹架），對角與並肩座位設計便於「兩兩傾聽」。\n"
            "• 差異化鷹架：學習單提供「空白圓點／畫圈框格」與提示句（「我先猜＿＿片，試試看除以 6 和除以 8…」），讓 C 咖孩子在學生自學階段也能先用具體猜測法動筆，進入組內共學後不會空手而來。"
        ),
        "four_elements": [
            ("維度一：\n課程與教材設計", "1. 教材結構化分析",
             "承接三年級第六單元「除法」之分裝/平分、餘數概念與除法直式，將單向計算轉化為單元後統整結構探索。"),
            ("維度一：\n課程與教材設計", "2. 概念定位",
             "定位於「餘數小於除數（r＜d）」與「乘除互逆（被除數＝除數×商＋餘數，R-3-1）」的深層連結與應用。"),
            ("維度一：\n課程與教材設計", "3. 學習起點診斷",
             "學生已熟練九九乘法與基本一位數除法直式，但在「已知商與餘數反推被除數」及「多條件交集推理」尚屬初次挑戰。"),
            ("維度一：\n課程與教材設計", "4. Jumping Task 挑戰性設計",
             "設定「Low Floor（29÷6暖身）→ High Ceiling（雙餘數謎題＋改裝4片守恆＋100以內+24規律）」，讓不同程度孩子都有探究空間。"),
            ("維度二：\n學生學習鷹架", "5. 自主探究任務",
             "「學生自學」階段給予 7 分鐘獨立靜思時間，透過暖身題定錨與閱讀線索卡，確保每位學生先產生自己的想法再進小組。"),
            ("維度二：\n學生學習鷹架", "6. 異質協同共學機制",
             "「組內共學」以「先聽卡關或最安靜同學的想法」為規範，鼓勵畫圖、列數字表與算式互相驗證，共同完成小白板。"),
            ("維度二：\n學生學習鷹架", "7. 認知衝突引導",
             "刻意設計「3 片算不算？」、「為什麼 8 片盒拆成 4 片盒餘數不變？」、「為何間隔是 24 不是 48？」三重認知衝突促進思辨。"),
            ("維度三：\n課堂言談與傾聽", "8. 傾聽關係營造",
             "課前約定學習共同體傾聽四常規：專注眼神、輕聲對話、向同伴提問、接力思考；教師不搶答、不立刻評斷對錯。"),
            ("維度三：\n課堂言談與傾聽", "9. 言談權力轉移",
             "在「組間互學」階段刻意由「試誤/列表組」先發表，再由「乘除互逆組」與「扣3對齊組」接棒補充，讓所有想法被看見。"),
            ("維度三：\n課堂言談與傾聽", "10. 六大理答對話預想",
             "預擬「轉引、轉問、反問、提示、釐清、深究」教師台詞，精準串聯生生對話，將碎片想法織成數學結構。"),
            ("維度四：\n評量與反思統整", "11. 形成性評量",
             "教師巡視記錄各組解題策略類型（表徵層次：圖像畫圈、數列試誤、乘法推算、先減3對齊），作為組間互學排序依據。"),
            ("維度四：\n評量與反思統整", "12. 多元表徵互學",
             "並列呈現「橫式/直式算式」、「乘法序列配對表」、「線段長條圖」，協助三年級具體運思期學童看見表徵間的等價關係。"),
            ("維度四：\n評量與反思統整", "13. 學習札記與後設反思",
             "「教師導學」尾聲保留 3 分鐘安靜書寫學習札記，記錄「我從哪位同學身上學到新招」及自我反思，沉澱單元學習遷移。")
        ],
        "sessions_focus": (
            "• 第 1～2 節（單元前段）：分裝（包含除）與平分（等分除）情境操作，認識除法算式、商與「餘數＜除數」。\n"
            "• 第 3～4 節（單元中段）：熟練十十乘法求商、除法直式計算（含 0 與 1 的除法）及乘除驗算。\n"
            "• 第 5 節（本節公開課｜單元學習後 Jumping Task）：透過四學結構化課堂（學生自學→組內共學→組間互學→教師導學），挑戰《神秘的餅乾罐》，整合餘數性質、乘除互逆與數列結構推理。"
        ),
        "lesson_flow": [
            ("階段一：\n學生自學\n（Low Floor）\n\n暖身定錨與\n跳躍任務初探",
             "1. 【課堂常規啟動】（1分）確認今日目標與學習共同體傾聽約定（專注看著說話的夥伴、不懂就問「為什麼」）。\n"
             "2. 【暖身基礎題：餅乾裝盒】（3分）\n"
             "   - 學生獨立讀題並於學習單寫出：29 片餅乾每 6 片裝 1 盒，可裝 4 盒、剩 5 片（29÷6＝4…5）。\n"
             "   - 針對妙妙的疑問「剩下 8 片沒關係吧？」獨立寫下判斷與理由。\n"
             "3. 【跳躍任務初探：神秘餅乾罐】（3分）\n"
             "   - 教師布題《神秘的餅乾罐（不到 50 片）》：每 6 片裝剩 3 片、每 8 片裝也剩 3 片。\n"
             "   - 學生安靜讀題 3 分鐘，在「學生自學區」至少寫出一種猜測數字或嘗試做法（如先猜 15、27、或寫出 6×□＋3）。",
             "• 【不急著對答案】自學階段保持安靜，讓每位孩子有獨立思考空間。\n"
             "• 【巡視診斷】教師走動觀察 C 咖學生是否能動筆：\n"
             "  - 若學生卡在暖身題：提示「畫畫看 6 個圈一盒」或「背 6 的乘法」。\n"
             "  - 若學生在跳躍任務發呆：輕聲「提示」：「先別管兩個線索，你能不能先隨便猜一個不到 50 的數字，試著除以 6 看看？」\n"
             "• 【開啟共學指令】「時間到！先在小組裡對一下暖身題，再看看大家各自猜了什麼數字！」",
             "7分"),
            ("階段二：\n組內共學\n（Jumping Task）\n\n異質協同與\n策略碰撞",
             "1. 【暖身核對】（2分）組內快速比對 29÷6＝4…5，形成「餘數 8 比除數 6 大，還能再裝 1 盒剩 2 片」的共識。\n"
             "2. 【核心探究：找出全部神秘片數】（6分）\n"
             "   - 輪流分享自學區的想法，由猜測或最需要幫忙的同學先說。\n"
             "   - 小組合作尋找 50 以內同時符合「÷6 餘 3」與「÷8 餘 3」的數字（發現 27；部分組別可能爭論「3 算不算？」）。\n"
             "3. 【跳躍追問：4 片一盒與 100 以內規律】（5分）\n"
             "   - 討論第 2 題：改裝每 4 片一盒剩幾片？（實算發現也剩 3，開始試圖解釋「8 片裡面有兩個 4 片」）。\n"
             "   - 進階組繼續挑戰第 3 題：100 以內還有哪些神秘數字？（51、75、99）。\n"
             "4. 【白板紀錄】將小組共識的算式、列表或畫圖寫在小組白板上。",
             "• 【教師角色：傾聽與催化】教師蹲下傾聽小組對話，嚴禁直接告訴學生「答案是 27」。\n"
             "• 【轉問】當學生問「老師 27 對嗎？」→「先別問我，問問看對面的小華，他用 8 的乘法驗算過了嗎？」\n"
             "• 【提示】若小組只用亂猜找不到答案 →「如果先把剩下沒裝進盒子裡的 3 片拿出來，盒子裡裝滿的部分有什麼特色？」\n"
             "• 【紀錄發表順序】教師暗中挑出三種具代表性的策略小組（列表組、乘除互逆組、先減3對齊組），預告稍後組間互學。",
             "13分"),
            ("階段三：\n組間互學\n（High Ceiling）\n\n多元策略發表\n與認知衝突思辨",
             "1. 【階梯式策略發表與連結】（7分）\n"
             "   - 第 1 組（列表配對法）：展示「6×1+3=9, 15, 21, 27…」與「8×1+3=11, 19, 27…」，圈出相同的 27。\n"
             "   - 第 2 組（乘除互逆法）：說明從大的除數 8 找比較快（8×3+3=27，再驗 27÷6=4…3）。\n"
             "   - 第 3 組（結構對齊法）：說明「先扣掉剩下的 3 片，找 6 和 8 都能剛好裝完的 24，再加回 3 就是 27！」\n"
             "2. 【全班聚焦三大衝突思辨】（6分）\n"
             "   - 衝突一（3 算不算？）：學生發現 3÷6=0…3、3÷8=0…3，辯論「一盒都沒裝滿算不算？」教師引導欣賞數學與生活條件。\n"
             "   - 衝突二（改 4 片為何也剩 3？）：同學上台畫圖示範把「1 盒 8 片」切成「2 盒 4 片」，全班頓悟「整盒都切乾淨了，只剩原本的 3 片」。\n"
             "   - 衝突三（下一個為什麼是 51 不是 75？）：對比「+48」與「+24」兩種猜想，發現 24 就能對齊，所以是 3、27、51、75、99。",
             "• 【轉引】「第 1 組是用兩排數字去對出 27，第 3 組卻先算出了 24！大家聽懂第 3 組的 24 是從哪裡來的嗎？請第 4 組試著說說看！」\n"
             "• 【釐清】複述學生口語：「你的意思是說，先把多出來的 3 片藏到口袋裡，剩下的餅乾就會同時是 6 盒排好和 8 盒排好，對嗎？」\n"
             "• 【反問】「為什麼改裝成每 4 片一盒，你連算都不用重算就知道一定剩 3 片？如果改成每 5 片一盒，還會剩 3 片嗎？」\n"
             "• 【深究】「為什麼 100 以內的神秘數字每隔 24 就出現一次，而不是 6×8＝48 才出現一次？」",
             "13分"),
            ("階段四：\n教師導學\n（Consolidation）\n\n結構統整與\n學習札記反思",
             "1. 【教師導學：提煉三把除法金鑰匙】（4分）\n"
             "   - 教師站在學生發表的白板旁，連結今日四學發現與課綱核心：\n"
             "     ① 金鑰匙 1（餘數守則）：餘數一定要比除數小（r＜d），所以剩 8 片還能再裝 1 盒。\n"
             "     ② 金鑰匙 2（乘除一家人 R-3-1）：「被除數＝除數×商＋餘數」，把餘數先拿走，剩下的就是整除的乘法倍數。\n"
             "     ③ 金鑰匙 3（結構守恆與對齊）：8 可以拆成兩個 4，所以餘數不變；6 和 8 在 24 會相遇，每次多 24 餘數都不變。\n"
             "2. 【安靜學習札記與後設反思】（3分）\n"
             "   - 學生在學習單「教師導學與學習札記區」靜心寫下：\n"
             "     (1) 我今天學會了誰的好方法？\n"
             "     (2) 關於除法與餘數，我發現了一個新秘密是……",
             "• 【畫龍點睛，不重講已會內容】教師導學不重頭講解題步驟，而是把學生的語言提升為可遷移的數學法則。\n"
             "• 【營造靜謐收尾】播放輕柔結束訊號或保持 3 分鐘安靜，讓孩子把剛剛的頓悟內化成文字。\n"
             "• 【課後延伸（選作）】如果神秘餅乾罐「÷6 缺 1 片、÷8 也缺 1 片」，又會是多少呢？留給孩子當課後思考彩蛋。",
             "7分")
        ],
        "dialogues": [
            ("學生（暖身題）：\n「29÷6＝3…11，或同意妙妙說剩下 8 片沒關係，反正已經裝好 3 盒了。」",
             "【學習診斷】\n停留在把數字分掉即可，尚未真正內化「餘數＜除數」的包含除意義（8 片還夠裝 1 盒 6 片）。",
             "反問\n＋\n提示",
             "「如果桌上還剩下 8 片餅乾，盒子一個可以裝 6 片，你真的不再裝一盒，就直接收工嗎？拿鉛筆把這 8 片再圈一次 6 片看看！」"),
            ("學生（自學/共學）：\n「老師，我不知道餅乾總共有幾片，要怎麼用除法算？算式寫不出來！」",
             "【學習診斷】\n習慣「被除數÷除數」的順向計算，在「未知被除數」的逆向結構卡住，尚未連結乘除互逆。",
             "提示\n＋\n轉問",
             "「先別急著寫『÷』！如果我說『每 6 片裝 1 盒，裝了 2 盒又多 3 片』，你能算出來總共有幾片嗎？問問旁邊的小宇，他剛剛是用哪種乘法算式倒推回來的？」"),
            ("學生（組內共學）：\n「我們找到了 27！27÷6＝4…3，27÷8＝3…3，答案就是 27！（問老師對不對）」",
             "【學習診斷】\n已成功運用試誤或列舉找到主解 27，但未察覺商為 0 的邊界解「3」，教師不直接宣布結束，要推動深度檢查。",
             "轉問\n＋\n反問",
             "「你們好快就找到 27 了！不過題目問『所有可能』的片數喔。如果小宇數的時候發現一盒都還沒裝滿（0 盒），只剩下 3 片，3 除以 6 和 3 除以 8 會剩幾片呢？問問同組夥伴，3 算不算？」"),
            ("學生（組間互學）：\n「第 3 組說先拿走 3 片算出 24，再加回 3。可是題目裡沒有 24 啊，24 是什麼？」",
             "【學習診斷】\n對「先扣掉餘數、找共同倍數」的抽象跳躍尚無法連結具體圖像，需要具體表徵搭橋。",
             "轉引\n＋\n釐清",
             "「這個問題太關鍵了！第 3 組，你們能不能用長條圖或畫盒子，指給大家看『藏起來的那 3 片』和『24 片』分別代表什麼？其他組聽聽看是不是這樣？」"),
            ("學生（小題 2）：\n「改裝成每 4 片一盒，我算 27÷4＝6…3，所以剩 3 片。」",
             "【學習診斷】\n能算出正確餘數，但僅停留在個案計算，尚未看到「除數 8 與除數 4」的包含結構。",
             "深究\n＋\n反問",
             "「算得好快！但假如今天餅乾多到有 800 多片，只要知道原本每 8 片一盒剩 3 片，你能不能『不用除法計算』就猜出改 4 片一盒會剩幾片？為什麼？如果改成 5 片一盒呢？」"),
            ("學生（小題 3 進階）：\n「我覺得 100 以內下一個是 27＋48＝75，因為 6×8＝48！」",
             "【學習診斷】\n非常優秀的乘法遷移！但誤以為 6 與 8 的最小公倍數是相乘（48），忽略了兩者在 24 就已經對齊（51）。",
             "轉引\n＋\n深究",
             "「哇，你想到了 6×8＝48，好棒的發現！可是剛剛第 2 組從列表裡卻找到了『51』，51 除以 6 和 8 也都餘 3 喔！請大家一起比對看看：從 27 到 51 只有多加 24，為什麼不用等到加 48 就已經對齊了？」")
        ]
    }


def build_lesson_plan(data):
    docx_path = os.path.join(OUT_DOC_DIR, "三年級數學第六單元除法_JumpingTask教案.docx")
    doc = docx.Document()
    for s in doc.sections:
        s.top_margin = Inches(0.58)
        s.bottom_margin = Inches(0.58)
        s.left_margin = Inches(0.75)
        s.right_margin = Inches(0.75)

    # Title
    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(6)
    r0 = p0.add_run(f"國民小學三年級數學領域 學習共同體公開課教案設計〔{data['school']}〕")
    r0.font.name = "標楷體"
    r0._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    r0.font.size = Pt(14.5)
    r0.font.bold = True
    r0.font.color.rgb = HEADER_TEXT_COLOR

    # Basic info table
    t_info = doc.add_table(rows=4, cols=4)
    format_table(t_info, [1.1, 2.3, 1.2, 2.4])
    info_rows = [
        ("授課年級", data["grade"], "授課日期", data["date"]),
        ("任教學科", data["subject"], "教學時間", "40 分鐘（單元學習後統整）"),
        ("教 學 者", data["teacher"], "共備團隊", data["partners"]),
        ("單元名稱", data["unit_name"], "教材版本", data["version"]),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(info_rows):
        row = t_info.rows[r_idx]
        set_cell_background(row.cells[0], PRIMARY_COLOR)
        set_cell_background(row.cells[2], PRIMARY_COLOR)
        set_cell_text(row.cells[0], k1, bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[1], v1, structured=False)
        set_cell_text(row.cells[2], k2, bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[3], v2, structured=False)
    add_table_spacer(doc, 8)

    # Table 0: Philosophy
    t0 = doc.add_table(rows=2, cols=1)
    format_table(t0, [7.0])
    set_cell_background(t0.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t0.rows[0].cells[0], "一、教學設計理念（學習共同體 × 以學生為中心四學策略）", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    keep_row_with_next(t0.rows[0])
    set_cell_text(t0.rows[1].cells[0], data["philosophy"], font_size=10)
    add_table_spacer(doc, 6)

    # Table 1: Competencies
    comps = data["competencies"]
    t1 = doc.add_table(rows=len(comps) + 2, cols=2)
    format_table(t1, [2.0, 5.0])
    t1.rows[0].cells[0].merge(t1.rows[0].cells[1])
    set_cell_background(t1.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t1.rows[0].cells[0], "二、核心素養（108 課綱總綱與數學領域具體內涵）", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    set_cell_background(t1.rows[1].cells[0], LIGHT_BG)
    set_cell_background(t1.rows[1].cells[1], LIGHT_BG)
    set_cell_text(t1.rows[1].cells[0], "總綱核心素養", bold=True, color_rgb=HEADER_TEXT_COLOR, structured=False)
    set_cell_text(t1.rows[1].cells[1], "數學領域具體內涵", bold=True, color_rgb=HEADER_TEXT_COLOR, structured=False)
    set_repeat_table_header(t1.rows[0])
    set_repeat_table_header(t1.rows[1])
    keep_row_with_next(t1.rows[0])
    keep_row_with_next(t1.rows[1])
    for idx, (gen, spec) in enumerate(comps):
        set_cell_text(t1.rows[idx + 2].cells[0], gen, bold=True, structured=False)
        set_cell_text(t1.rows[idx + 2].cells[1], spec)
    add_table_spacer(doc, 6)

    # Table 2: Learning Performance & Content
    t2 = doc.add_table(rows=3, cols=2)
    format_table(t2, [1.5, 5.5])
    t2.rows[0].cells[0].merge(t2.rows[0].cells[1])
    set_cell_background(t2.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t2.rows[0].cells[0], "三、單元對應之「學習表現」與「學習內容」及學習目標", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    set_cell_background(t2.rows[1].cells[0], LIGHT_BG)
    set_cell_text(t2.rows[1].cells[0], "學習表現", bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_cell_text(t2.rows[1].cells[1], data["learning_performance"])
    set_cell_background(t2.rows[2].cells[0], LIGHT_BG)
    set_cell_text(t2.rows[2].cells[0], "學習內容\n與\n學習目標", bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_cell_text(t2.rows[2].cells[1], data["learning_content_goals"])
    set_repeat_table_header(t2.rows[0])
    keep_row_with_next(t2.rows[0])
    add_table_spacer(doc, 6)

    # Table 3: Structure & Students
    t3 = doc.add_table(rows=4, cols=1)
    format_table(t3, [7.0])
    set_cell_background(t3.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t3.rows[0].cells[0], "四、教材組織與學生起點行為分析", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    set_repeat_table_header(t3.rows[0])
    keep_row_with_next(t3.rows[0])
    set_cell_text(t3.rows[1].cells[0], "（一）Jumping Task 任務結構與數學內涵分析：\n" + data["structure_analysis"])
    set_cell_text(t3.rows[2].cells[0], "（二）學生可能面臨學習的困難與迷思診斷：\n" + data["struggles_findings"])
    set_cell_text(t3.rows[3].cells[0], "（三）差異化分組與特殊學生協同鷹架：\n" + data["special_students"])
    add_table_spacer(doc, 6)

    # Table 4: 13 rationale items
    elems = data["four_elements"]
    t4 = doc.add_table(rows=len(elems) + 2, cols=3)
    format_table(t4, [1.25, 1.75, 4.0])
    t4.rows[0].cells[0].merge(t4.rows[0].cells[2])
    set_cell_background(t4.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t4.rows[0].cells[0], "五、四大維度 13 項教學設計理據表", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    for c_idx, h_text in enumerate(["教學維度", "設計項目", "具體設計理據與課堂落實"]):
        set_cell_background(t4.rows[1].cells[c_idx], LIGHT_BG)
        set_cell_text(t4.rows[1].cells[c_idx], h_text, bold=True, font_size=9.5, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_repeat_table_header(t4.rows[0])
    set_repeat_table_header(t4.rows[1])
    keep_row_with_next(t4.rows[0])
    keep_row_with_next(t4.rows[1])
    for idx, (cat, item, cont) in enumerate(elems):
        row = t4.rows[idx + 2]
        set_cell_background(row.cells[0], LIGHT_BG)
        set_cell_text(row.cells[0], cat, bold=True, font_size=9.5, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[1], item, bold=True, font_size=9.5, structured=False)
        set_cell_text(row.cells[2], cont, font_size=9.5)
    add_table_spacer(doc, 6)

    # Table 5: Sessions overview
    t5 = doc.add_table(rows=2, cols=1)
    format_table(t5, [7.0])
    set_cell_background(t5.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t5.rows[0].cells[0], "六、第六單元《除法》各節次學習脈絡與本節公開課定位", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    keep_row_with_next(t5.rows[0])
    set_cell_text(t5.rows[1].cells[0], data["sessions_focus"])
    add_table_spacer(doc, 6)

    # Table 6: 40-min Lesson Flow (4 Core Stages)
    flow = data["lesson_flow"]
    t6 = doc.add_table(rows=len(flow) + 2, cols=4)
    format_table(t6, [1.15, 2.95, 2.35, 0.55])
    t6.rows[0].cells[0].merge(t6.rows[0].cells[3])
    set_cell_background(t6.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t6.rows[0].cells[0], "七、40 分鐘 Jumping Task 四核心階段教學活動流程（學生自學→組內共學→組間互學→教師導學）",
                  bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    for c_idx, h_text in enumerate(["核心階段", "教學活動內容（含學生學習事實）", "教師支援、結構化引導與理答策略", "時間"]):
        set_cell_background(t6.rows[1].cells[c_idx], LIGHT_BG)
        set_cell_text(t6.rows[1].cells[c_idx], h_text, bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_repeat_table_header(t6.rows[0])
    set_repeat_table_header(t6.rows[1])
    keep_row_with_next(t6.rows[0])
    keep_row_with_next(t6.rows[1])
    stage_colors = [LIGHT_BG, LIGHT_GREEN_BG, LIGHT_AMBER_BG, LIGHT_PURPLE_BG]
    for idx, (fl, act, sup, tm) in enumerate(flow):
        row = t6.rows[idx + 2]
        set_cell_background(row.cells[0], stage_colors[idx % 4])
        set_cell_text(row.cells[0], fl, bold=True, font_size=9.5, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[1], act, font_size=9.5)
        set_cell_text(row.cells[2], sup, font_size=9.5)
        set_cell_text(row.cells[3], tm, bold=True, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    add_table_spacer(doc, 6)

    # Table 7: Six Dialogue Strategies
    diags = data["dialogues"]
    t7 = doc.add_table(rows=len(diags) + 2, cols=4)
    format_table(t7, [2.0, 1.8, 0.8, 2.4])
    t7.rows[0].cells[0].merge(t7.rows[0].cells[3])
    set_cell_background(t7.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t7.rows[0].cells[0], "八、學習共同體六大理答對話策略預想表（轉引、轉問、反問、提示、釐清、深究）",
                  bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    for c_idx, h_text in enumerate(["預想的學生回應／卡點", "學習診斷與判讀", "理答策略", "教師具體引導台詞"]):
        set_cell_background(t7.rows[1].cells[c_idx], LIGHT_BG)
        set_cell_text(t7.rows[1].cells[c_idx], h_text, bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_repeat_table_header(t7.rows[0])
    set_repeat_table_header(t7.rows[1])
    keep_row_with_next(t7.rows[0])
    keep_row_with_next(t7.rows[1])
    for idx, (resp, diag, strat, line) in enumerate(diags):
        row = t7.rows[idx + 2]
        set_cell_text(row.cells[0], resp, font_size=9.5)
        set_cell_text(row.cells[1], diag, font_size=9.5)
        set_cell_background(row.cells[2], LIGHT_BG)
        set_cell_text(row.cells[2], strat, bold=True, font_size=9.5, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[3], line, font_size=9.5)
    add_table_spacer(doc, 6)
    doc.add_page_break()

    # Table 8: Observation Record Form
    obs_rows = [
        ("學生自學階段\n（00'–07'）", "學生是否能讀懂暖身題並獨自下筆？遇跳躍任務卡關時的眼神、姿態為何？", ""),
        ("組內共學階段\n（07'–20'）", "組員是否呈現「身體前傾、注視說話者」的傾聽姿態？弱勢/沉默學生何時開口？", ""),
        ("組間互學階段\n（20'–33'）", "不同組別的策略是否被真實聆聽並互相引用？學生產生認知跳躍（頓悟）的關鍵時刻為何？", ""),
        ("教師導學階段\n（33'–40'）", "教師是否成功將生生對話提煉為「餘數性質、乘除互逆、結構對齊」核心概念？札記反思深度為何？", ""),
    ]
    t8 = doc.add_table(rows=len(obs_rows) + 2, cols=3)
    format_table(t8, [1.4, 3.0, 2.6])
    t8.rows[0].cells[0].merge(t8.rows[0].cells[2])
    set_cell_background(t8.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t8.rows[0].cells[0], "九、公開課觀課紀錄與議課焦點表（觀察學生學習事實）", bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    for c_idx, h_text in enumerate(["觀察階段", "議課觀察焦點", "課堂真實學習事實紀錄（座位／人名／對話）"]):
        set_cell_background(t8.rows[1].cells[c_idx], LIGHT_BG)
        set_cell_text(t8.rows[1].cells[c_idx], h_text, bold=True, color_rgb=HEADER_TEXT_COLOR, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
    set_repeat_table_header(t8.rows[0])
    set_repeat_table_header(t8.rows[1])
    keep_row_with_next(t8.rows[0])
    keep_row_with_next(t8.rows[1])
    for idx, (st, fc, rec) in enumerate(obs_rows):
        row = t8.rows[idx + 2]
        set_cell_text(row.cells[0], st, bold=True, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, structured=False)
        set_cell_text(row.cells[1], fc, font_size=9.5)
        set_cell_text(row.cells[2], rec, font_size=9.5, structured=False)

    doc.save(docx_path)
    print("Saved Lesson Plan DOCX:", docx_path)
    return docx_path


def build_lesson_plan_md(data):
    md_path = os.path.join(OUT_DOC_DIR, "三年級數學第六單元除法_JumpingTask教案.md")
    lines = [
        "# 國民小學三年級數學領域 學習共同體公開課教案設計",
        f"## {data['unit_name']}",
        "",
        "### 基本資料",
        f"- **授課年級**：{data['grade']}",
        f"- **任教學科**：{data['subject']}",
        "- **授課時間**：40 分鐘（第六單元學習後統整課）",
        f"- **適用版本**：{data['version']}",
        f"- **設計團隊**：{data['teacher']}（{data['partners']}）",
        "",
        "---",
        "",
        "### 一、教學設計理念",
        data["philosophy"],
        "",
        "### 二、核心素養（108 課綱）",
    ]
    for g, s in data["competencies"]:
        lines.append(f"- **{g}**：{s}")
    lines += [
        "",
        "### 三、單元對應之「學習表現」與「學習內容」",
        "#### 學習表現",
        data["learning_performance"],
        "",
        "#### 學習內容與學習目標",
        data["learning_content_goals"],
        "",
        "### 四、教材組織與學生起點分析",
        "#### （一）Jumping Task 任務結構與數學內涵分析",
        data["structure_analysis"],
        "",
        "#### （二）學生可能面臨學習的困難與迷思診斷",
        data["struggles_findings"],
        "",
        "#### （三）差異化分組與特殊學生協同鷹架",
        data["special_students"],
        "",
        "### 五、四大維度 13 項教學設計理據表",
        "| 維度 | 項目 | 設計理據說明 |",
        "| :--- | :--- | :--- |",
    ]
    for cat, item, cont in data["four_elements"]:
        cat_c = cat.replace("\n", "")
        lines.append(f"| {cat_c} | {item} | {cont} |")
    lines += [
        "",
        "### 六、第六單元各節次學習脈絡",
        data["sessions_focus"],
        "",
        "### 七、40 分鐘四核心階段教學活動流程（學生自學 → 組內共學 → 組間互學 → 教師導學）",
        "| 核心階段 | 時間 | 教學活動內容（含學生學習事實） | 教師支援、結構化引導與理答策略 |",
        "| :--- | :---: | :--- | :--- |",
    ]
    for fl, act, sup, tm in data["lesson_flow"]:
        fl_c = fl.replace("\n", " ")
        act_c = act.replace("\n", "<br>")
        sup_c = sup.replace("\n", "<br>")
        lines.append(f"| **{fl_c}** | {tm} | {act_c} | {sup_c} |")
    lines += [
        "",
        "### 八、學習共同體六大理答對話策略預想表",
        "| 預想的學生回應／卡點 | 學習診斷與判讀 | 理答策略 | 教師具體引導台詞 |",
        "| :--- | :--- | :---: | :--- |",
    ]
    for resp, diag, strat, line in data["dialogues"]:
        lines.append(
            f"| {resp.replace(chr(10), '<br>')} | {diag.replace(chr(10), '<br>')} | **{strat.replace(chr(10), ' ')}** | {line} |"
        )
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("Saved Lesson Plan MD:", md_path)
    return md_path


def build_worksheet_docx():
    ws_path = os.path.join(OUT_DOC_DIR, "三年級數學第六單元除法_學生學習單.docx")
    doc = docx.Document()
    for s in doc.sections:
        s.top_margin = Inches(0.45)
        s.bottom_margin = Inches(0.45)
        s.left_margin = Inches(0.60)
        s.right_margin = Inches(0.60)

    # Header Title
    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(2)
    r0 = p0.add_run("三年級數學 第六單元《除法》探索學習單：神秘的餅乾罐大破解！")
    r0.font.name = "微軟正黑體"
    r0._element.rPr.rFonts.set(qn("w:eastAsia"), "微軟正黑體")
    r0.font.size = Pt(14.5)
    r0.font.bold = True
    r0.font.color.rgb = HEADER_TEXT_COLOR

    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(5)
    r1 = p1.add_run("班級：三年＿＿班　　座號：＿＿　　姓名：＿＿＿＿＿＿　　第＿＿組")
    r1.font.name = "微軟正黑體"
    r1._element.rPr.rFonts.set(qn("w:eastAsia"), "微軟正黑體")
    r1.font.size = Pt(10.5)

    # Part 1: Self-Learning (Warmup + First Try) -> Fits cleanly on Page 1
    t1 = doc.add_table(rows=4, cols=1)
    format_table(t1, [7.3])
    set_cell_background(t1.rows[0].cells[0], PRIMARY_COLOR)
    set_cell_text(t1.rows[0].cells[0], "【第一站】學生自學區（安靜獨立思考，用鉛筆畫畫看、算算看）",
                  bold=True, font_size=11, color_rgb=HEADER_TEXT_COLOR, structured=False)
    keep_row_with_next(t1.rows[0])

    # Row 1: Warmup problem
    c_warm = t1.rows[1].cells[0]
    set_cell_text(
        c_warm,
        "【暖身題：園遊會餅乾裝盒】廚房烤好了 29 片手工餅乾：\n"
        "1. 如果每 6 片裝成 1 盒，最多可以裝滿幾盒？還剩下幾片？\n"
        "   我的算式（橫式或直式）：\n\n"
        "   答：最多裝（　　）盒，剩下（　　）片。\n"
        "2. 妙妙說：「我裝完之後還剩下 8 片，沒關係吧！」你同意嗎？\n"
        "   □ 同意　□ 不同意，因為：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿",
        font_size=10,
        preserve_blank_lines=True
    )

    # Row 2: Jumping Task prompt & diagram
    c_jt_prompt = t1.rows[2].cells[0]
    set_cell_text(
        c_jt_prompt,
        "【跳躍挑戰題：神秘的餅乾罐】小宇幫老師數一罐「神秘餅乾」，這罐餅乾不到 50 片：\n"
        "• 線索 A：每 6 片裝成一盒，最後會剩下 3 片。\n"
        "• 線索 B：改用每 8 片裝成一盒，最後也會剩下 3 片。",
        font_size=10
    )

    diag2 = os.path.join(IMG_DIR, "02_跳躍任務_神秘餅乾罐線索.png")
    if os.path.exists(diag2):
        p_img = c_jt_prompt.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(3)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.add_run().add_picture(diag2, width=Inches(4.35))

    # Row 3: Personal initial guess
    set_cell_text(
        t1.rows[3].cells[0],
        "✎ 我的第一步嘗試（自學區）：先寫下你猜測的數字，或試著用畫圖／乘法／除法找線索！\n\n\n",
        font_size=10,
        preserve_blank_lines=True
    )

    doc.add_page_break()

    # Part 2: Intra-group Co-learning -> Page 2
    t2 = doc.add_table(rows=4, cols=1)
    format_table(t2, [7.3])
    for row in t2.rows:
        set_cell_margins(row.cells[0], top=65, bottom=65, left=140, right=140)
    set_cell_background(t2.rows[0].cells[0], "D1FAE5")
    set_cell_text(t2.rows[0].cells[0], "【第二站】組內共學區（4人輕聲討論，專注聽夥伴怎麼想）",
                  bold=True, font_size=11, color_rgb=RGBColor(22, 101, 52), structured=False)
    keep_row_with_next(t2.rows[0])
    set_cell_text(
        t2.rows[1].cells[0],
        "任務 1：這罐神秘餅乾（不到 50 片）可能有幾片？（請小組一起找出「全部可能」的片數！）\n"
        "我們小組的做法（可以列表、畫長條圖、或寫乘除算式）：\n\n\n"
        "▶ 我們找到所有可能的答案是：＿＿＿＿＿＿＿＿＿＿＿＿＿ 片（小組檢查過都符合線索 A 和 B 嗎？ □ 是）",
        font_size=10,
        preserve_blank_lines=True
    )
    set_cell_text(
        t2.rows[2].cells[0],
        "任務 2：如果把這些餅乾改裝成「每 4 片一盒」，最後會剩下幾片？為什麼？\n"
        "▶ 剩下（　　）片。我們的理由（畫圖或寫字說明）：\n\n",
        font_size=10,
        preserve_blank_lines=True
    )
    set_cell_text(
        t2.rows[3].cells[0],
        "任務 3（★ 超級挑戰）：如果餅乾罐最多有 100 片，還有哪些神秘數字？你們發現了什麼規律？\n\n",
        font_size=10,
        preserve_blank_lines=True
    )

    add_table_spacer(doc, 4)

    # Part 3: Inter-group Mutual Learning
    t3 = doc.add_table(rows=2, cols=1)
    format_table(t3, [7.3])
    for row in t3.rows:
        set_cell_margins(row.cells[0], top=65, bottom=65, left=140, right=140)
    set_cell_background(t3.rows[0].cells[0], "FEF3C7")
    set_cell_text(t3.rows[0].cells[0], "【第三站】組間互學筆記區（看看別組怎麼想，把好方法借回家！）",
                  bold=True, font_size=11, color_rgb=RGBColor(146, 64, 14), structured=False)
    keep_row_with_next(t3.rows[0])
    set_cell_text(
        t3.rows[1].cells[0],
        "• 我聽到第＿＿組的好方法是：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿\n"
        "• 大家討論「3 片算不算？」和「為什麼會出現 24？」之後，我的新發現：\n",
        font_size=10,
        preserve_blank_lines=True
    )

    add_table_spacer(doc, 4)

    # Part 4: Teacher Synthesis & Reflection
    t4 = doc.add_table(rows=2, cols=1)
    format_table(t4, [7.3])
    for row in t4.rows:
        set_cell_margins(row.cells[0], top=65, bottom=65, left=140, right=140)
    set_cell_background(t4.rows[0].cells[0], "EDE9FE")
    set_cell_text(t4.rows[0].cells[0], "【第四站】教師導學與我的學習札記（靜心思考 3 分鐘）",
                  bold=True, font_size=11, color_rgb=RGBColor(91, 33, 182), structured=False)
    keep_row_with_next(t4.rows[0])
    set_cell_text(
        t4.rows[1].cells[0],
        "1. 除法三把金鑰匙：餘數要比除數（　　）；被除數 ＝（　　　）× 商 ＋（　　　）。\n"
        "2. 今天這堂課，我最想感謝的一位同學是＿＿＿＿＿，因為他教會我：＿＿＿＿＿＿＿＿＿＿＿＿＿＿\n"
        "3. 自我檢核：□ 我今天有專心看著同學傾聽　□ 我有勇敢說出自己的想法或提問　□ 我懂了「除法與餘數」的新秘密！",
        font_size=10
    )

    try:
        doc.save(ws_path)
        print("Saved Worksheet DOCX:", ws_path)
        return ws_path
    except PermissionError:
        alt_path = ws_path.replace(".docx", "_排版修正版.docx")
        doc.save(alt_path)
        print("Original worksheet locked; saved to:", alt_path)
        return alt_path


if __name__ == "__main__":
    data = get_lesson_data()
    build_lesson_plan(data)
    build_lesson_plan_md(data)
    build_worksheet_docx()
