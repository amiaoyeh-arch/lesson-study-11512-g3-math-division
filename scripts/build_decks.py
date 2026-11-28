# -*- coding: utf-8 -*-
"""
Build the 40-minute Grade 3 Unit 6 (Division) Jumping Task Classroom Decks:
1. Interactive RWD HTML Deck (with stage countdown timers & Base64 embedded images)
2. 16:9 Big-Font PPTX Deck
3. 16:9 High-Resolution Vector PDF Deck (via Edge Headless)
"""
import os
import sys
import base64
import subprocess
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

BASE_DIR = r"E:\2026AI_agent\2026學習共同體課例分享\11512_3年級數學_除法"
ASSETS_DIR = os.path.join(BASE_DIR, "assets")
DIAG_DIR = os.path.join(BASE_DIR, "03_題目圖檔與視覺素材")
OUT_DECK_DIR = os.path.join(BASE_DIR, "01_簡報與互動導學")
os.makedirs(OUT_DECK_DIR, exist_ok=True)


def get_b64(img_path):
    if os.path.exists(img_path):
        ext = os.path.splitext(img_path)[1].lower().replace(".", "")
        if ext == "jpg":
            ext = "jpeg"
        with open(img_path, "rb") as f:
            return f"data:image/{ext};base64,{base64.b64encode(f.read()).decode('utf-8')}"
    return ""


def build_interactive_html_and_pdf():
    b64_think = get_b64(os.path.join(ASSETS_DIR, "thinking_kid.png"))
    b64_group = get_b64(os.path.join(ASSETS_DIR, "group_discuss.png"))
    b64_listen = get_b64(os.path.join(ASSETS_DIR, "listening_pair.png"))
    b64_share = get_b64(os.path.join(ASSETS_DIR, "intergroup_share.png"))
    b64_write = get_b64(os.path.join(ASSETS_DIR, "quiet_writing.png"))

    b64_d1 = get_b64(os.path.join(DIAG_DIR, "01_暖身題_餅乾裝盒圖.png"))
    b64_d2 = get_b64(os.path.join(DIAG_DIR, "02_跳躍任務_神秘餅乾罐線索.png"))
    b64_d3 = get_b64(os.path.join(DIAG_DIR, "03_解法結構_四種策略比較圖.png"))
    b64_d4 = get_b64(os.path.join(DIAG_DIR, "04_進階規律_100以內神秘數字線.png"))

    slides = [
        # Slide 1: Cover
        f"""
        <div class="slide active" data-time="0">
            <div class="cover-layout">
                <div class="cover-left-visual">
                    <img src="{b64_think}" class="cover-img-top" alt="思考學生">
                    <img src="{b64_group}" class="cover-img-bot" alt="小組共學">
                </div>
                <div class="cover-right-content">
                    <div style="display:inline-block; background:#3F98DE; color:#fff; font-weight:800; padding:6px 16px; border-radius:20px; font-size:0.95rem; margin-bottom:14px; width:fit-content;">
                        三年級數學｜第六單元：除法｜單元統整 Jumping Task
                    </div>
                    <h1 style="font-size:2.45rem; color:#1a365d; font-weight:900; line-height:1.25; margin-bottom:12px;">
                        神秘的餅乾罐大破解！
                    </h1>
                    <p style="font-size:1.25rem; color:#2b6cb0; font-weight:700; margin-bottom:18px;">
                        從「算對除法」到「看懂餘數與乘除結構」的四學探索課
                    </p>
                    <div class="card" style="background:rgba(255,255,255,0.92); border-color:#bee3f8; gap:8px;">
                        <div style="font-weight:800; color:#1a365d; font-size:1.05rem;">⏱️ 今日 40 分鐘學習節奏（以學生為中心四學策略）</div>
                        <div style="display:grid; grid-template-columns:1fr 1fr; gap:8px; font-size:0.98rem;">
                            <div style="background:#ebf8ff; padding:6px 10px; border-radius:8px;"><b>① 學生自學</b>（7 分鐘）</div>
                            <div style="background:#f0fff4; padding:6px 10px; border-radius:8px;"><b>② 組內共學</b>（13 分鐘）</div>
                            <div style="background:#fffbeb; padding:6px 10px; border-radius:8px;"><b>③ 組間互學</b>（13 分鐘）</div>
                            <div style="background:#faf5ff; padding:6px 10px; border-radius:8px;"><b>④ 教師導學</b>（7 分鐘）</div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        """,

        # Slide 2: Classroom Norms (50% image cards)
        f"""
        <div class="slide" data-time="60">
            <div class="slide-header">
                <div class="slide-title">🌱 學習共同體課堂約定：安心傾聽、互相借力</div>
                <div class="slide-badge">課前暖心約定</div>
            </div>
            <div class="grid-4">
                <div class="card">
                    <div class="rule-card-50">
                        <img src="{b64_listen}" alt="專注傾聽">
                        <div class="rule-card-50-text">
                            <h3>👂 1. 身體轉向・溫柔傾聽</h3>
                            <p>當同學開口時，眼睛看著說話的人，認真聽完對方的想法，不打斷、不嘲笑。</p>
                        </div>
                    </div>
                </div>
                <div class="card">
                    <div class="rule-card-50">
                        <img src="{b64_group}" alt="輕聲對話">
                        <div class="rule-card-50-text">
                            <h3>💬 2. 輕聲共學・勇於提問</h3>
                            <p>遇到卡住的地方，不要自己發呆，可以輕聲問旁邊夥伴：「這一步你是怎麼想的？」</p>
                        </div>
                    </div>
                </div>
                <div class="card">
                    <div class="rule-card-50">
                        <img src="{b64_think}" alt="先想再說">
                        <div class="rule-card-50-text">
                            <h3>✏️ 3. 先有想法・再進小組</h3>
                            <p>自學時先用鉛筆寫下自己的猜測或畫圖，哪怕只試出一個數字，也是超棒的貢獻！</p>
                        </div>
                    </div>
                </div>
                <div class="card">
                    <div class="rule-card-50">
                        <img src="{b64_share}" alt="接力思考">
                        <div class="rule-card-50-text">
                            <h3>🧩 4. 借力思考・看見不同</h3>
                            <p>好方法不只一種！聽聽別組的做法，想想「為什麼這樣算也會得到一樣的答案？」</p>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        """,

        # Slide 3: Stage 1 - Part A Warmup (7 min timer)
        f"""
        <div class="slide" data-time="420">
            <div class="slide-header">
                <div class="slide-title">🔍 階段一：學生自學（1/2）暖身定錨：餅乾裝盒</div>
                <div class="slide-badge" style="background:#3182CE;">學生自學｜共 7 分鐘</div>
            </div>
            <div class="grid-2">
                <div class="card card-highlight">
                    <div>
                        <h3 style="color:#1a365d; font-size:1.35rem; margin-bottom:10px;">🍪 暖身任務（3 分鐘獨立完成）</h3>
                        <p class="text-lg" style="margin-bottom:12px;">
                            三年級園遊會烤好了 <b class="color-red">29 片</b> 手工餅乾：
                        </p>
                        <div class="formula-box" style="background:#fff; font-weight:600; line-height:1.65;">
                            <b>1.</b> 如果 <b>每 6 片裝成 1 盒</b>，最多可以裝滿幾盒？還剩下幾片？請寫出算式。<br><br>
                            <b>2.</b> 妙妙說：「我裝完之後還剩下 <span class="color-red">8 片</span>，沒關係吧！」<br>
                            　你同意妙妙的說法嗎？為什麼？
                        </div>
                    </div>
                    <div style="background:#fff; border:1.5px dashed #3182CE; border-radius:10px; padding:10px 14px; font-size:0.98rem; color:#2b6cb0;">
                        💡 <b>自學小提醒：</b>安靜在學習單寫下算式與理由，寫完請翻看下一題開始猜想喔！
                    </div>
                </div>
                <div class="geometry-zone">
                    <img src="{b64_d1}" alt="暖身題餅乾裝盒圖">
                </div>
            </div>
        </div>
        """,

        # Slide 4: Stage 1 - Part B Jumping Task First Look
        f"""
        <div class="slide" data-time="180">
            <div class="slide-header">
                <div class="slide-title">🚀 階段一：學生自學（2/2）跳躍任務初探：神秘餅乾罐</div>
                <div class="slide-badge" style="background:#3182CE;">學生自學｜先想 3 分鐘</div>
            </div>
            <div class="grid-2">
                <div class="card">
                    <div>
                        <h3 style="color:#553C9A; font-size:1.35rem; margin-bottom:10px;">🏺 神秘的餅乾罐</h3>
                        <p class="text-lg" style="margin-bottom:10px;">
                            小宇幫老師數一罐神秘餅乾，這罐餅乾 <b class="color-red">不到 50 片</b>：
                        </p>
                        <div class="formula-box" style="border-left-color:#3182CE;">
                            📌 <b>線索 A</b>：每 <b>6 片</b>裝成一盒，最後剩下 <b>3 片</b>。
                        </div>
                        <div class="formula-box" style="border-left-color:#2F855A; background:#f0fff4;">
                            📌 <b>線索 B</b>：每 <b>8 片</b>裝成一盒，最後也剩下 <b>3 片</b>。
                        </div>
                        <p class="text-lg" style="margin-top:10px; font-weight:700; color:#1a365d;">
                            ✏️ 請先自己試試看：寫下你猜的一個數字，或列出符合線索 A 的數字！
                        </p>
                    </div>
                    <div style="background:#faf5ff; border:1.5px dashed #805AD5; border-radius:10px; padding:10px 14px; font-size:0.95rem; color:#553C9A;">
                        🤫 <b>保持安靜：</b>先不要偷看或問同學，把你的「第一步嘗試」寫在學習單自學區！
                    </div>
                </div>
                <div class="geometry-zone">
                    <img src="{b64_d2}" alt="神秘餅乾罐線索圖">
                </div>
            </div>
        </div>
        """,

        # Slide 5: Stage 2 - Intra-group Co-learning (13 min timer)
        f"""
        <div class="slide" data-time="780">
            <div class="slide-header">
                <div class="slide-title">🤝 階段二：組內共學 — 小組破解神秘餅乾罐</div>
                <div class="slide-badge" style="background:#276749;">組內共學｜13 分鐘</div>
            </div>
            <div class="grid-2">
                <div class="card card-green">
                    <div>
                        <h3 style="color:#22543D; font-size:1.3rem; margin-bottom:10px;">📋 四人小組任務清單</h3>
                        <ol style="padding-left:22px; line-height:1.75; font-size:1.05rem;">
                            <li><b>暖身對焦（2分）</b>：核對 29÷6，確認為什麼「剩 8 片」不行。</li>
                            <li><b>找出全部答案（6分）</b>：不到 50 片裡，<b>哪些數字</b>同時符合線索 A 和 B？<br>
                                <span style="color:#c53030; font-size:0.95rem;">（小提醒：確定只有 1 個答案嗎？再檢查一次喔！）</span></li>
                            <li><b>思考挑戰 2（3分）</b>：改裝成「每 <b>4 片</b>一盒」會剩幾片？<b>不用重算也能解釋嗎？</b></li>
                            <li><b>進階彩蛋 3（2分）</b>：最多 100 片的話，還能推算出哪些神秘數字？</li>
                        </ol>
                    </div>
                    <div style="background:#fff; border:2px solid #276749; border-radius:10px; padding:10px 14px; font-size:0.96rem; color:#22543D;">
                        ✍️ 請將你們小組「最清楚的做法」（算式、列表或畫圖）寫在小組白板上！
                    </div>
                </div>
                <div class="geometry-zone">
                    <img src="{b64_d2}" alt="小組跳躍挑戰題圖">
                </div>
            </div>
        </div>
        """,

        # Slide 6: Stage 3 - Inter-group Mutual Learning (13 min timer)
        f"""
        <div class="slide" data-time="780">
            <div class="slide-header">
                <div class="slide-title">🌟 階段三：組間互學 — 多元策略大公開與思辨</div>
                <div class="slide-badge" style="background:#D69E2E;">組間互學｜13 分鐘</div>
            </div>
            <div class="grid-2">
                <div class="card" style="background:#fffbeb; border-color:#ecc94b;">
                    <div>
                        <h3 style="color:#744210; font-size:1.3rem; margin-bottom:10px;">🗣️ 發表與全班思辨三大焦點</h3>
                        <div class="formula-box" style="background:#fff; border-left-color:#3182CE;">
                            <b>焦點 1｜「3 片」算不算答案？</b><br>
                            3 ÷ 6 ＝ 0（盒）… 3（片），一盒都沒裝滿算不算呢？
                        </div>
                        <div class="formula-box" style="background:#fff; border-left-color:#2F855A;">
                            <b>焦點 2｜為什麼改裝「每 4 片一盒」也剩 3 片？</b><br>
                            如果餅乾有 800 多片，為什麼不用重算就知道？
                        </div>
                        <div class="formula-box" style="background:#fff; border-left-color:#C53030;">
                            <b>焦點 3｜100 以內下一個是 51 還是 75？</b><br>
                            為什麼不用等到 +48，只要 +24 就會再次對齊？
                        </div>
                    </div>
                    <div style="font-size:0.96rem; color:#744210; font-weight:700;">
                        👂 聽聽看別組跟我們哪裡不一樣？把好方法記在學習單「第三站」！
                    </div>
                </div>
                <div class="geometry-zone">
                    <img src="{b64_share}" alt="組間發表與聆聽" style="max-height:92%; border-radius:10px;">
                </div>
            </div>
        </div>
        """,

        # Slide 7: Stage 4A - Teacher Synthesis (Visual Comparison)
        f"""
        <div class="slide" data-time="240">
            <div class="slide-header">
                <div class="slide-title">🔑 階段四：教師導學（1/2）看懂除法背後的結構</div>
                <div class="slide-badge" style="background:#6B46C1;">教師導學｜結構統整</div>
            </div>
            <div style="flex:1; min-height:0; display:flex; flex-direction:column; gap:10px;">
                <div class="geometry-zone" style="flex:1; min-height:0; padding:6px; overflow:hidden;">
                    <img src="{b64_d3}" alt="多元策略比較圖" style="max-height:430px; max-width:100%; width:auto; height:auto; object-fit:contain;">
                </div>
                <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:12px; flex-shrink:0;">
                    <div style="background:#ebf8ff; padding:8px 12px; border-radius:8px; border-left:4px solid #3182CE; font-size:0.95rem;">
                        <b>金鑰匙 1：餘數守則</b><br>餘數一定要比除數小（r ＜ d）
                    </div>
                    <div style="background:#f0fff4; padding:8px 12px; border-radius:8px; border-left:4px solid #276749; font-size:0.95rem;">
                        <b>金鑰匙 2：乘除一家人</b><br>被除數 ＝ 除數 × 商 ＋ 餘數
                    </div>
                    <div style="background:#fff5f5; padding:8px 12px; border-radius:8px; border-left:4px solid #c53030; font-size:0.95rem;">
                        <b>金鑰匙 3：拿走餘數找對齊</b><br>8 拆成兩個 4，整盒都不影響餘數！
                    </div>
                </div>
            </div>
        </div>
        """,

        # Slide 8: Stage 4B - High Ceiling Number Line + Quiet Reflection (3 min)
        f"""
        <div class="slide" data-time="180">
            <div class="slide-header">
                <div class="slide-title">📝 階段四：教師導學（2/2）100 以內規律與學習札記</div>
                <div class="slide-badge" style="background:#6B46C1;">教師導學與反思｜3 分鐘</div>
            </div>
            <div style="flex:1; min-height:0; display:flex; flex-direction:column; gap:12px;">
                <div class="geometry-zone" style="flex:0 0 285px; min-height:0; padding:6px; overflow:hidden;">
                    <img src="{b64_d4}" alt="100以內神秘數字線" style="max-height:265px; max-width:100%; width:auto; height:auto; object-fit:contain;">
                </div>
                <div class="grid-2" style="flex:1; min-height:0;">
                    <div class="card" style="background:#faf5ff; border-color:#b794f4; justify-content:center; padding:12px 16px;">
                        <h3 style="color:#553C9A; font-size:1.18rem; margin-bottom:6px;">✍️ 靜心書寫學習札記（3 分鐘）</h3>
                        <p style="font-size:0.98rem; line-height:1.55;">
                            1. 今天我最想感謝哪一位同學？他教會我什麼好方法？<br>
                            2. 關於「除法與餘數」，我學到的新秘密是……<br>
                            <span style="color:#6B46C1; font-size:0.92rem;">🎁 課後思考彩蛋：如果這罐餅乾「÷6 缺 1 片、÷8 也缺 1 片」，會是多少呢？</span>
                        </p>
                    </div>
                    <div class="reflect-img-box" style="height:100%; max-height:220px; margin-top:0;">
                        <img src="{b64_write}" alt="靜心書寫反思" style="width:100%; height:100%; object-fit:cover;">
                    </div>
                </div>
            </div>
        </div>
        """
    ]

    slides_joined = "\n".join(slides)
    html_content = f"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>三年級數學第六單元《除法》Jumping Task 互動導學簡報</title>
    <style>
        :root {{
            --primary: #1a365d;
            --secondary: #3F98DE;
            --accent: #276749;
            --highlight: #c53030;
            --border-color: #cbd5e0;
            --card-bg: #ffffff;
            --text-dark: #2d3748;
        }}
        * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: 'Microsoft JhengHei', -apple-system, BlinkMacSystemFont, sans-serif; }}
        body {{ background: #edf2f7; color: var(--text-dark); display: flex; flex-direction: column; align-items: center; justify-content: center; min-height: 100vh; padding: 10px; }}
        #deck-container {{ width: 96vw; max-width: 1400px; aspect-ratio: 16 / 9; background: var(--card-bg); border-radius: 16px; box-shadow: 0 16px 40px rgba(0, 30, 60, 0.15); border: 2px solid var(--border-color); position: relative; overflow: hidden; display: flex; flex-direction: column; }}
        .slides-wrapper {{ flex: 1; position: relative; width: 100%; height: calc(100% - 64px); }}
        .slide {{ position: absolute; top: 0; left: 0; width: 100%; height: 100%; padding: 20px 32px; display: none; flex-direction: column; background: linear-gradient(135deg, #ffffff 0%, #f7fafc 100%); overflow-y: auto; }}
        .slide.active {{ display: flex; }}
        .slide-header {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 2px solid var(--border-color); padding-bottom: 8px; }}
        .slide-title {{ font-size: 1.5rem; font-weight: 800; color: var(--primary); }}
        .slide-badge {{ font-size: 0.92rem; font-weight: 700; color: #fff; background: var(--secondary); padding: 4px 14px; border-radius: 20px; }}
        .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 18px; flex: 1; align-items: stretch; min-height: 0; }}
        .grid-4 {{ display: grid; grid-template-columns: 1fr 1fr; grid-template-rows: 1fr 1fr; gap: 14px; flex: 1; min-height: 0; }}
        .card {{ background: #fff; border: 1.5px solid var(--border-color); border-radius: 12px; padding: 14px 16px; box-shadow: 0 4px 12px rgba(0,0,0,0.03); display: flex; flex-direction: column; justify-content: space-between; }}
        .card-highlight {{ border-color: var(--secondary); background: #ebf8ff; }}
        .card-green {{ border-color: var(--accent); background: #f0fff4; }}
        .rule-card-50 {{ display: flex; gap: 14px; align-items: center; height: 100%; }}
        .rule-card-50 img {{ width: 48%; height: 95%; max-height: 185px; object-fit: cover; border-radius: 10px; border: 2px solid #cbd5e0; flex-shrink: 0; }}
        .rule-card-50-text {{ width: 52%; display: flex; flex-direction: column; justify-content: center; }}
        .rule-card-50-text h3 {{ color: var(--primary); font-size: 1.18rem; margin-bottom: 6px; font-weight: 800; }}
        .rule-card-50-text p {{ font-size: 0.96rem; line-height: 1.5; color: #2d3748; }}
        .geometry-zone {{ display: flex; flex-direction: column; align-items: center; justify-content: center; background: #ffffff; border: 2px solid #cbd5e0; border-radius: 12px; padding: 10px; min-height: 0; }}
        .geometry-zone img {{ max-width: 98%; max-height: 98%; object-fit: contain; border-radius: 8px; }}
        .controls-bar {{ height: 64px; background: #fff; border-top: 1.5px solid var(--border-color); display: flex; align-items: center; justify-content: space-between; padding: 0 24px; flex-shrink: 0; }}
        .timer-zone {{ display: flex; align-items: center; gap: 10px; background: #edf2f7; padding: 6px 14px; border-radius: 30px; border: 1px solid var(--border-color); }}
        .timer-display {{ font-size: 1.3rem; font-family: 'Courier New', monospace; font-weight: 800; color: var(--primary); min-width: 68px; text-align: center; }}
        .timer-btn {{ background: var(--secondary); color: white; border: none; padding: 5px 12px; font-size: 0.88rem; font-weight: bold; border-radius: 6px; cursor: pointer; }}
        .timer-btn.stop {{ background: #e53e3e; }}
        .nav-btn {{ background: var(--primary); color: white; border: none; padding: 7px 15px; font-size: 0.92rem; font-weight: bold; border-radius: 8px; cursor: pointer; }}
        .nav-btn:hover {{ background: var(--secondary); }}
        .nav-btn:disabled {{ background: #cbd5e0; cursor: not-allowed; }}
        .formula-box {{ background: #f7fafc; border-left: 4px solid var(--secondary); padding: 10px 14px; margin: 8px 0; font-size: 1.02rem; color: var(--primary); border-radius: 0 8px 8px 0; }}
        .text-lg {{ font-size: 1.05rem; line-height: 1.6; }}
        .color-red {{ color: var(--highlight); }}
        .cover-layout {{ display: grid; grid-template-columns: 300px 1fr; gap: 28px; width: 100%; height: 100%; align-items: center; background: radial-gradient(circle at center, #ebf8ff 0%, #ffffff 80%); border-radius: 12px; padding: 24px 32px; border: 2px solid #bee3f8; }}
        .cover-left-visual {{ display: flex; flex-direction: column; gap: 14px; align-items: center; justify-content: center; height: 100%; }}
        .cover-img-top {{ width: 155px; height: 155px; border-radius: 50%; border: 4px solid #3F98DE; box-shadow: 0 6px 16px rgba(63,152,222,0.25); object-fit: cover; }}
        .cover-img-bot {{ width: 280px; height: 195px; border-radius: 12px; border: 3px solid #276749; box-shadow: 0 8px 20px rgba(39,103,73,0.2); object-fit: cover; }}
        .cover-right-content {{ display: flex; flex-direction: column; justify-content: center; }}
        .reflect-img-box {{ width: 100%; border-radius: 10px; overflow: hidden; border: 1.5px solid #cbd5e0; }}
        .reflect-img-box img {{ width: 100%; height: 100%; object-fit: cover; }}
    </style>
</head>
<body>
<div id="deck-container">
    <div class="slides-wrapper">{slides_joined}</div>
    <div class="controls-bar">
        <div class="timer-zone">
            <span style="font-weight:bold; color:var(--primary); font-size:0.92rem;">⏱️ 階段倒數：</span>
            <span class="timer-display" id="timer">00:00</span>
            <button class="timer-btn" id="startBtn" onclick="toggleTimer()">開始</button>
            <button class="timer-btn" style="background:#718096;" onclick="resetTimer()">重設</button>
        </div>
        <div style="display:flex; gap:10px; align-items:center;">
            <button class="nav-btn" id="prevBtn" onclick="prevSlide()">◀ 上一頁</button>
            <span id="slideNum" style="font-weight:bold; font-size:1rem; min-width:55px; text-align:center;">1 / {len(slides)}</span>
            <button class="nav-btn" id="nextBtn" onclick="nextSlide()">下一頁 ▶</button>
            <button class="nav-btn" style="background:#4a5568;" onclick="toggleFullScreen()">⛶ 全螢幕</button>
        </div>
    </div>
</div>
<script>
    let currentSlide = 0;
    const slides = document.querySelectorAll('.slide');
    const totalSlides = slides.length;
    const slideNumDisplay = document.getElementById('slideNum');
    const prevBtn = document.getElementById('prevBtn');
    const nextBtn = document.getElementById('nextBtn');
    const timerDisplay = document.getElementById('timer');
    const startBtn = document.getElementById('startBtn');
    let timerSeconds = 0, timerInterval = null, isRunning = false;

    function updateSlide() {{
        slides.forEach((s, idx) => s.classList.toggle('active', idx === currentSlide));
        slideNumDisplay.textContent = `${{currentSlide + 1}} / ${{totalSlides}}`;
        prevBtn.disabled = (currentSlide === 0);
        nextBtn.disabled = (currentSlide === totalSlides - 1);
        resetTimer(parseInt(slides[currentSlide].getAttribute('data-time')) || 0);
    }}
    function nextSlide() {{ if (currentSlide < totalSlides - 1) {{ currentSlide++; updateSlide(); }} }}
    function prevSlide() {{ if (currentSlide > 0) {{ currentSlide--; updateSlide(); }} }}
    function formatTime(s) {{
        const m = Math.floor(s / 60).toString().padStart(2, '0');
        const sec = (s % 60).toString().padStart(2, '0');
        return `${{m}}:${{sec}}`;
    }}
    function toggleTimer() {{
        if (isRunning) {{
            clearInterval(timerInterval); startBtn.textContent = '繼續'; startBtn.classList.remove('stop'); isRunning = false;
        }} else {{
            if (timerSeconds <= 0) return;
            isRunning = true; startBtn.textContent = '暫停'; startBtn.classList.add('stop');
            timerInterval = setInterval(() => {{
                if (timerSeconds > 0) {{ timerSeconds--; timerDisplay.textContent = formatTime(timerSeconds); }}
                else {{
                    clearInterval(timerInterval); isRunning = false; startBtn.textContent = '開始'; startBtn.classList.remove('stop');
                    alert('⏰ 階段時間到！請同學整理紀錄，準備進入下一階段。');
                }}
            }}, 1000);
        }}
    }}
    function resetTimer(sec) {{
        clearInterval(timerInterval); isRunning = false; startBtn.textContent = '開始'; startBtn.classList.remove('stop');
        timerSeconds = (sec !== undefined) ? sec : (parseInt(slides[currentSlide].getAttribute('data-time')) || 0);
        timerDisplay.textContent = formatTime(timerSeconds);
    }}
    document.addEventListener('keydown', (e) => {{
        if (['ArrowRight', 'PageDown', ' '].includes(e.key)) nextSlide();
        else if (['ArrowLeft', 'PageUp'].includes(e.key)) prevSlide();
        else if (e.key === 'f' || e.key === 'F') toggleFullScreen();
    }});
    function toggleFullScreen() {{
        if (!document.fullscreenElement) document.documentElement.requestFullscreen();
        else document.exitFullscreen();
    }}
    updateSlide();
</script>
</body>
</html>"""

    html_out = os.path.join(OUT_DECK_DIR, "三年級除法_JumpingTask互動導學簡報.html")
    with open(html_out, "w", encoding="utf-8") as f:
        f.write(html_content)
    print("Saved Interactive HTML:", html_out)

    # Create print-friendly HTML for 16:9 Vector PDF export
    print_html_content = html_content.replace(
        "<style>",
        """<style>
        @page { size: 13.333in 7.5in; margin: 0; }
        @media print {
            body { background: #fff !important; padding: 0 !important; display: block !important; }
            #deck-container { width: 100% !important; max-width: none !important; height: auto !important; aspect-ratio: auto !important; border: none !important; box-shadow: none !important; border-radius: 0 !important; overflow: visible !important; }
            .slides-wrapper { height: auto !important; position: static !important; }
            .slide { position: static !important; display: flex !important; width: 13.333in !important; height: 7.5in !important; page-break-after: always; break-after: page; overflow: hidden !important; }
            .slide:last-child { page-break-after: auto; }
            .controls-bar { display: none !important; }
        }
        """
    )
    print_html_tmp = os.path.join(BASE_DIR, "scripts", "_print_deck.html")
    with open(print_html_tmp, "w", encoding="utf-8") as f:
        f.write(print_html_content)

    pdf_out = os.path.join(OUT_DECK_DIR, "三年級除法_JumpingTask教學簡報.pdf")
    edge_path = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    if not os.path.exists(edge_path):
        edge_path = r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
    subprocess.run([
        edge_path,
        "--headless",
        "--disable-gpu",
        "--run-all-compositor-stages-before-draw",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_out}",
        print_html_tmp
    ], capture_output=True)
    if os.path.exists(print_html_tmp):
        os.remove(print_html_tmp)
    print("Saved 16:9 PDF:", pdf_out, os.path.exists(pdf_out))


def build_pptx():
    NAVY = RGBColor(26, 54, 93)
    BLUE = RGBColor(63, 152, 222)
    DARK_GRAY = RGBColor(45, 55, 72)
    GREEN = RGBColor(39, 103, 73)
    RED = RGBColor(197, 48, 48)
    PURPLE = RGBColor(91, 33, 182)
    AMBER = RGBColor(180, 83, 9)
    BG_BOX = RGBColor(247, 250, 252)
    BG_BLUE = RGBColor(235, 248, 255)
    BG_GREEN = RGBColor(240, 255, 244)
    BG_AMBER = RGBColor(255, 251, 235)
    BG_PURPLE = RGBColor(250, 245, 255)
    BORDER = RGBColor(203, 213, 224)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def add_header(slide, title, badge, badge_color=BLUE):
        tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.3), Inches(12.2), Inches(0.75))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r1 = p.add_run()
        r1.text = title
        r1.font.name = "微軟正黑體"
        r1.font.size = Pt(24)
        r1.font.bold = True
        r1.font.color.rgb = NAVY
        if badge:
            r2 = p.add_run()
            r2.text = f"   [{badge}]"
            r2.font.name = "微軟正黑體"
            r2.font.size = Pt(15)
            r2.font.bold = True
            r2.font.color.rgb = badge_color

    def add_box(slide, x, y, w, h, bg_color, border_color):
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = bg_color
        sh.line.color.rgb = border_color
        sh.line.width = Pt(1.8)
        return sh

    def add_text_lines(slide, x, y, w, h, items):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for idx, (text, sz, bold, color) in enumerate(items):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(6)
            r = p.add_run()
            r.text = text
            r.font.name = "微軟正黑體"
            r.font.size = Pt(sz)
            r.font.bold = bold
            r.font.color.rgb = color

    p_think = os.path.join(ASSETS_DIR, "thinking_kid.png")
    p_group = os.path.join(ASSETS_DIR, "group_discuss.png")
    p_listen = os.path.join(ASSETS_DIR, "listening_pair.png")
    p_share = os.path.join(ASSETS_DIR, "intergroup_share.png")
    p_write = os.path.join(ASSETS_DIR, "quiet_writing.png")
    p_d1 = os.path.join(DIAG_DIR, "01_暖身題_餅乾裝盒圖.png")
    p_d2 = os.path.join(DIAG_DIR, "02_跳躍任務_神秘餅乾罐線索.png")
    p_d3 = os.path.join(DIAG_DIR, "03_解法結構_四種策略比較圖.png")
    p_d4 = os.path.join(DIAG_DIR, "04_進階規律_100以內神秘數字線.png")

    # Slide 1: Cover
    s1 = prs.slides.add_slide(blank)
    add_box(s1, 0.5, 0.5, 12.333, 6.5, BG_BLUE, BLUE)
    if os.path.exists(p_think):
        s1.shapes.add_picture(p_think, Inches(1.2), Inches(0.95), Inches(2.2), Inches(2.2))
    if os.path.exists(p_group):
        s1.shapes.add_picture(p_group, Inches(0.85), Inches(3.55), Inches(3.0), Inches(2.24))
    add_text_lines(s1, 4.3, 1.05, 8.1, 5.4, [
        ("【 三年級數學｜第六單元：除法｜單元統整 Jumping Task 】", 16, True, BLUE),
        ("神秘的餅乾罐大破解！", 36, True, NAVY),
        ("從「算對除法」到「看懂餘數與乘除結構」的四學探索課", 19, True, BLUE),
        ("今日 40 分鐘以學生為中心四學流程：", 15, True, DARK_GRAY),
        ("① 學生自學（7分） → ② 組內共學（13分）", 15, False, DARK_GRAY),
        ("③ 組間互學（13分） → ④ 教師導學（7分）", 15, False, DARK_GRAY),
    ])

    # Slide 2: Norms
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "學習共同體課堂約定：安心傾聽、互相借力", "課前約定")
    cards = [
        (0.55, 1.2, p_listen, "1. 身體轉向・溫柔傾聽", "眼睛看著說話的人，認真聽完想法，不打斷、不嘲笑。"),
        (6.8, 1.2, p_group, "2. 輕聲共學・勇於提問", "卡住時輕聲問夥伴：「這一步你是怎麼想的？」"),
        (0.55, 4.25, p_think, "3. 先有想法・再進小組", "自學先寫下自己的猜測或畫圖，試出一個數字也很棒！"),
        (6.8, 4.25, p_share, "4. 借力思考・看見不同", "聽聽別組的做法，思考為什麼不同方法答案一樣？"),
    ]
    for x, y, img_p, h_t, b_t in cards:
        add_box(s2, x, y, 5.95, 2.75, BG_BOX, BORDER)
        if os.path.exists(img_p):
            s2.shapes.add_picture(img_p, Inches(x + 0.18), Inches(y + 0.25), Inches(2.5), Inches(2.2))
        add_text_lines(s2, x + 2.85, y + 0.45, 2.9, 2.0, [
            (h_t, 16, True, NAVY),
            (b_t, 13.5, False, DARK_GRAY)
        ])

    # Slide 3: Stage 1A Warmup
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "階段一：學生自學（1/2）暖身定錨：餅乾裝盒", "學生自學 3 分鐘", BLUE)
    add_box(s3, 0.55, 1.2, 5.6, 5.7, BG_BLUE, BLUE)
    add_text_lines(s3, 0.85, 1.45, 5.0, 5.2, [
        ("暖身任務（請獨立在學習單完成）", 19, True, NAVY),
        ("廚房烤好了 29 片手工餅乾：", 16, True, DARK_GRAY),
        ("1. 如果每 6 片裝成 1 盒，最多可以裝滿幾盒？還剩下幾片？請寫出算式。", 16, False, DARK_GRAY),
        ("2. 妙妙說：「我裝完之後還剩下 8 片，沒關係吧！」你同意妙妙的說法嗎？為什麼？", 16, True, RED),
        ("💡 寫完後安靜翻看下一題，先開始猜想喔！", 14, True, BLUE),
    ])
    add_box(s3, 6.4, 1.2, 6.38, 5.7, RGBColor(255, 255, 255), BORDER)
    if os.path.exists(p_d1):
        s3.shapes.add_picture(p_d1, Inches(6.55), Inches(1.65), Inches(6.08))

    # Slide 4: Stage 1B Jumping Task First Look
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "階段一：學生自學（2/2）跳躍任務初探：神秘餅乾罐", "學生自學 3 分鐘", BLUE)
    add_box(s4, 0.55, 1.2, 5.6, 5.7, BG_BOX, PURPLE)
    add_text_lines(s4, 0.85, 1.45, 5.0, 5.2, [
        ("神秘的餅乾罐（不到 50 片）", 20, True, PURPLE),
        ("• 線索 A：每 6 片裝成一盒，最後剩下 3 片。", 16, True, NAVY),
        ("• 線索 B：每 8 片裝成一盒，最後也剩下 3 片。", 16, True, GREEN),
        ("✏️ 個人自學任務：", 16, True, RED),
        ("先保持安靜，在學習單寫下你猜測的數字，或試著列出除以 6 餘 3 的數字！", 15, False, DARK_GRAY),
    ])
    add_box(s4, 6.4, 1.2, 6.38, 5.7, RGBColor(255, 255, 255), BORDER)
    if os.path.exists(p_d2):
        s4.shapes.add_picture(p_d2, Inches(6.55), Inches(1.55), Inches(6.08))

    # Slide 5: Stage 2 Intra-group Co-learning
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "階段二：組內共學 — 小組破解神秘餅乾罐", "組內共學 13 分鐘", GREEN)
    add_box(s5, 0.55, 1.2, 5.6, 5.7, BG_GREEN, GREEN)
    add_text_lines(s5, 0.85, 1.45, 5.0, 5.2, [
        ("四人小組合作任務", 20, True, GREEN),
        ("1. 暖身核對：確認 29÷6，為何剩 8 片不行。", 15, False, DARK_GRAY),
        ("2. 找出全部答案：不到 50 片中，有哪些數同時符合線索 A 和 B？（確定只有 1 個嗎？）", 15, True, NAVY),
        ("3. 跳躍追問：改裝「每 4 片一盒」剩幾片？不用重算也能解釋嗎？", 15, False, DARK_GRAY),
        ("4. 進階挑戰：最多 100 片，還能推算哪些數？", 15, True, PURPLE),
        ("✍️ 請把組內做法（算式/列表/畫圖）寫上白板！", 14, True, GREEN),
    ])
    add_box(s5, 6.4, 1.2, 6.38, 5.7, RGBColor(255, 255, 255), BORDER)
    if os.path.exists(p_d2):
        s5.shapes.add_picture(p_d2, Inches(6.55), Inches(1.55), Inches(6.08))

    # Slide 6: Stage 3 Inter-group Mutual Learning
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "階段三：組間互學 — 多元策略公開與三大思辨", "組間互學 13 分鐘", AMBER)
    add_box(s6, 0.55, 1.2, 6.2, 5.7, BG_AMBER, AMBER)
    add_text_lines(s6, 0.85, 1.45, 5.6, 5.2, [
        ("全班聚焦三大認知衝突", 20, True, AMBER),
        ("焦點 1｜「3 片」算不算答案？", 16, True, NAVY),
        ("   3 ÷ 6 ＝ 0（盒）… 3（片），沒裝滿算嗎？", 14.5, False, DARK_GRAY),
        ("焦點 2｜為何改「每 4 片一盒」也剩 3 片？", 16, True, GREEN),
        ("   把「8 片一盒」拆成 4 片，發生什麼事？", 14.5, False, DARK_GRAY),
        ("焦點 3｜100 以內下一個是 51 還是 75？", 16, True, RED),
        ("   為什麼不用等到 +48，+24 就對齊了？", 14.5, False, DARK_GRAY),
    ])
    add_box(s6, 7.0, 1.2, 5.78, 5.7, RGBColor(255, 255, 255), BORDER)
    if os.path.exists(p_share):
        s6.shapes.add_picture(p_share, Inches(7.2), Inches(1.75), Inches(5.38))

    # Slide 7: Stage 4A Teacher Synthesis
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "階段四：教師導學（1/2）看懂除法背後的結構", "教師導學 4 分鐘", PURPLE)
    if os.path.exists(p_d3):
        s7.shapes.add_picture(p_d3, Inches(0.8), Inches(1.05), Inches(8.6))
    add_box(s7, 9.55, 1.15, 3.25, 5.6, BG_PURPLE, PURPLE)
    add_text_lines(s7, 9.75, 1.35, 2.85, 5.2, [
        ("除法三把金鑰匙", 18, True, PURPLE),
        ("🔑 1. 餘數守則\n餘數必小於除數（r＜d）", 14.5, True, NAVY),
        ("🔑 2. 乘除一家人\n被除數＝除數×商＋餘數", 14.5, True, GREEN),
        ("🔑 3. 拿走餘數找對齊\n8 拆成 4＋4，整盒不影響餘數！", 14.5, True, RED),
    ])

    # Slide 8: Stage 4B Number Line & Quiet Reflection
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "階段四：教師導學（2/2）100 以內規律與學習札記", "教師導學與反思 3 分鐘", PURPLE)
    if os.path.exists(p_d4):
        s8.shapes.add_picture(p_d4, Inches(1.2), Inches(1.05), Inches(10.9))
    add_box(s8, 0.55, 4.7, 6.8, 2.35, BG_PURPLE, PURPLE)
    add_text_lines(s8, 0.8, 4.85, 6.3, 2.0, [
        ("📝 靜心書寫學習札記（3 分鐘）", 17, True, PURPLE),
        ("1. 今天最想感謝哪位同學？他教會我什麼好方法？", 14, False, DARK_GRAY),
        ("2. 關於「除法與餘數」，我發現的新秘密是……", 14, False, DARK_GRAY),
        ("🎁 彩蛋思考：如果「÷6 缺 1 片、÷8 也缺 1 片」是多少？", 13.5, True, RED),
    ])
    if os.path.exists(p_write):
        s8.shapes.add_picture(p_write, Inches(7.6), Inches(4.7), Inches(5.15), Inches(2.35))

    pptx_out = os.path.join(OUT_DECK_DIR, "三年級除法_JumpingTask教學簡報.pptx")
    prs.save(pptx_out)
    print("Saved 16:9 PPTX:", pptx_out)


if __name__ == "__main__":
    build_interactive_html_and_pdf()
    build_pptx()
