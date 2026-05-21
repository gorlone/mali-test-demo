import streamlit as st
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from openai import OpenAI
import io
import json
import re
import time
import datetime
from collections import Counter
import threading
import os


# ================= 配置区域 =================
API_KEY = "sk-6f69f011eee94d36aceb2d728ff0c388" #这里写你的API KEY
BASE_URL = "https://api.deepseek.com" #这里写提供AI服务的接口地址
LOG_FILE = "usage_audit.jsonl"             # 审计日志文件名
LOG_LOCK = threading.Lock()

# --- 新增：自动管理用户名单的逻辑 ---
USER_DB_FILE = "allowed_users.json"

def load_allowed_users():
    """从本地 JSON 加载用户名单，如果不存在则初始化"""
    import os
    if not os.path.exists(USER_DB_FILE):
        # 初始默认名单（你可以根据需要修改这里）
        default_data = {"users": ["石成", "王建华", "卿浪", "石天浩"]}
        with open(USER_DB_FILE, "w", encoding="utf-8") as f:
            json.dump(default_data, f, ensure_ascii=False, indent=4)
        return default_data["users"]
    
    try:
        with open(USER_DB_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data.get("users", [])
    except Exception:
        return ["章鱼哥是xxxxxx"]

def save_allowed_users(user_list):
    """将最新的名单保存回本地 JSON 文件"""
    with open(USER_DB_FILE, "w", encoding="utf-8") as f:
        json.dump({"users":xss}, f, ensure_ascii=False, indent=4)

# 核心：将名单存入 Streamlit 的 session_state 以便全局同步
if "allowed_users_list" not in st.session_state:
    st.session_state.allowed_users_list = load_allowed_users()

# 这一行很重要：让后续代码依然能通过这个变量名拿到名单
ALLOWED_USERS = st.session_state.allowed_users_list 
DEVELOPER_NAMES = ["章鱼哥"]               # 拥有查看后台权限的用户名
# ===========================================

st.set_page_config(
    page_title="Word 排版小助手(prod)", 
    page_icon="🐟", 
    layout="wide", 
    initial_sidebar_state="expanded"
)
def save_audit_log(username, user_input, report_summary):
    """记录用户操作到本地文件"""
    log_entry = {
        "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "username": username,
        "input": user_input,
        "result": report_summary
    }
    with LOG_LOCK:
        try:
            with open(LOG_FILE, "a", encoding="utf-8") as f:
                f.write(json.dumps(log_entry, ensure_ascii=False) + "\n")
        except Exception as e:
            pass # 防止写日志失败导致程序崩溃 

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "current_user" not in st.session_state:
    st.session_state.current_user = None

def check_login():
    input_name = st.session_state.get("username_input", "").strip()
    # 关键：使用 session_state 中的名单进行校验
    if input_name in st.session_state.allowed_users_list or input_name in DEVELOPER_NAMES:
        st.session_state.authenticated = True
        st.session_state.current_user = input_name
    else:
        st.error(f"❌ '{input_name}' 不在授权名单中。")

# 强制拦截：未登录则停止后续代码执行
if not st.session_state.authenticated:
    col1, col2, col3 = st.columns([1, 1.5, 1])
    
    with col2:
        st.markdown("<br><br><br><br>", unsafe_allow_html=True)
        
        # 高级感标题设计
        st.markdown("""
            <div style='text-align: center; margin-bottom: 2rem;'>
                <h1 style='color: #0F172A; font-size: 2.2rem; font-weight: 800; letter-spacing: -1px;'>
                    🖋️ Word 排版助手
                </h1>
                <p style='color: #64748B; font-size: 1rem; margin-top: 5px;'>
                    通信头部·售前团队提供技术支持
                </p>
            </div>
        """, unsafe_allow_html=True)
        
        # 登录输入区
        with st.container(border=True): # Streamlit 1.30+ 原生带边框的容器
            st.markdown("##### 身份验证")
            st.text_input("请输入您的真实姓名", key="username_input", placeholder="例如：张三...", label_visibility="collapsed")
            
            # 使用 type="primary" 让按钮变色，配合后续的 CSS 变得更有质感
            if st.button("进入系统", type="primary", use_container_width=True):
                check_login()
                if st.session_state.authenticated: 
                    st.rerun()
    st.stop()

#  UI 皮肤层 

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Zcool+KuaiLe&family=Roboto:wght@400;700&display=swap');
    
    /* 基础背景设置 */
    .stApp {
        background-color: #F0F2F6;
        background-image: linear-gradient(#E1E4E8 1px, transparent 1px), linear-gradient(90deg, #E1E4E8 1px, transparent 1px);
        background-size: 20px 20px;
        color: #2C3E50;
        font-family: 'Roboto', sans-serif;
    }
    
    /* 隐藏默认元素 */
    #MainMenu {visibility: hidden;} footer {visibility: hidden;} header {visibility: hidden;}
    
    /* 顶部 Banner 样式 */
    .hero-banner {
        padding: 2rem; border-radius: 15px;
        background: linear-gradient(135deg, #4A90E2 0%, #00C6FF 100%);
        color: white; margin-bottom: 2rem;
        box-shadow: 0 10px 20px rgba(74, 144, 226, 0.3);
        display: flex; justify-content: space-between; align-items: center;
        overflow: hidden; /* 防止动画溢出 */
    }
    .hero-title { font-family: 'Helvetica Neue', sans-serif; font-size: 2.5rem; font-weight: 800; text-shadow: 2px 2px 0px #2A5CA8; }
    .hero-subtitle { font-family: 'Zcool KuaiLe', cursive; font-size: 1.0rem; opacity: 0.9; margin-top: 5px; }
    
    /* --- 动画特效 START --- */
    
    /* 定义浮动摇摆动画 */
    @keyframes swim {
        0% { transform: translateY(0px) rotate(0deg); }
        25% { transform: translateY(-5px) rotate(-5deg); } /* 向上浮动 + 歪头 */
        50% { transform: translateY(0px) rotate(0deg); }
        75% { transform: translateY(5px) rotate(5deg); }   /* 向下沉 + 反向歪头 */
        100% { transform: translateY(0px) rotate(0deg); }
    }

    .mascot { 
        font-size: 4rem; /* 放大鱼 */
        animation: swim 4s ease-in-out infinite; /* 4秒循环一次，模拟水流 */
        cursor: pointer; /* 鼠标放上去变小手 */
        transition: all 0.3s ease; /* 过渡效果 */
        filter: drop-shadow(0 5px 5px rgba(0,0,0,0.2)); /* 加个影子 */
    }

    /* 鼠标悬停特效：惊吓放大 */
    .mascot:hover {
        transform: scale(1.3) rotate(360deg) !important; /* 鼠标放上去旋转一圈 */
        animation: none; /* 暂停游泳动画 */
    }
    
    /* --- 动画特效 END --- */

    /* 侧边栏与按钮样式 */
    [data-testid="stSidebar"] { background-color: #FFFFFF; border-right: 1px solid #E1E4E8; }
    .stButton>button {
        background: linear-gradient(45deg, #FF6B35, #FF9F43); color: white; border: none; border-radius: 8px; font-weight: bold; letter-spacing: 1px; box-shadow: 0 4px 10px rgba(255, 107, 53, 0.4); transition: all 0.3s;
    }
    .stButton>button:hover { transform: translateY(-2px); box-shadow: 0 8px 15px rgba(255, 107, 53, 0.6); color: white; }
    
    /* 聊天框样式 */
    div[data-testid="stChatMessageContent"] {
        background: white; border-radius: 15px; padding: 15px; box-shadow: 0 2px 5px rgba(0,0,0,0.05); border-left: 4px solid #4A90E2;
    }
    .main .block-container { max-width: 95% !important; padding: 2rem !important; padding-bottom: 5rem !important; }
    [data-testid="stChatInput"] { max-width: 95% !important; }
</style>
""", unsafe_allow_html=True)

#  1. 样式解析器 
# =======================================================
class StyleResolver:
    @staticmethod
    def get_font_from_xml(element):
        if element is None: return None
        rPr = element.find(qn('w:rPr')) if element.tag.endswith('pPr') else element
        if rPr is None: return None
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is not None:
            return rFonts.get(qn('w:eastAsia')) or rFonts.get(qn('w:ascii'))
        return None

    @staticmethod
    def get_color_from_xml(element):
        if element is None: return None
        rPr = element.find(qn('w:rPr')) if element.tag.endswith('pPr') else element
        if rPr is None: return None
        color = rPr.find(qn('w:color'))
        if color is not None:
            val = color.get(qn('w:val'))
            if val and val != 'auto': return val
        return None

    @staticmethod
    def resolve_run_property(paragraph, func):
        if paragraph.runs:
            for run in paragraph.runs[:3]: 
                if run.text.strip():
                    val = func(run._element.rPr)
                    if val: return val
        style = paragraph.style
        while style:
            if style.element.rPr is not None:
                val = func(style.element.rPr)
                if val: return val
            style = style.base_style
        return None

    @staticmethod
    def extract_style_from_paragraph(p):
        params = {}
        f_name = StyleResolver.resolve_run_property(p, StyleResolver.get_font_from_xml)
        if f_name: params["font_name"] = f_name
        f_size = None
        for run in p.runs:
            if run.text.strip() and run.font.size:
                f_size = run.font.size.pt; break
        if not f_size and p.style.font.size: f_size = p.style.font.size.pt
        if f_size: params["font_size_pt"] = f_size
        c_hex = StyleResolver.resolve_run_property(p, StyleResolver.get_color_from_xml)
        if c_hex:
            try: params["color_rgb"] = [int(c_hex[i:i+2], 16) for i in (0, 2, 4)]
            except: pass
        for run in p.runs:
            if run.bold: params["is_bold"] = True; break
            
        pPr = p._element.pPr
        if pPr is not None:
            ind = pPr.find(qn('w:ind'))
            if ind is not None:
                chars = ind.get(qn('w:firstLineChars'))
                if chars: params['indent_chars'] = int(chars) / 100
            spacing = pPr.find(qn('w:spacing'))
            if spacing is not None:
                line = spacing.get(qn('w:line'))
                if line: params['line_spacing'] = float(line) / 240 
        jc = pPr.find(qn('w:jc'))
        if jc is not None: params['alignment'] = jc.get(qn('w:val')).upper()
        return params

    @staticmethod
    def extract_template_config(doc):
        config = {"body_params": {}, "heading_params": {}, "table_params": {}, "image_params": {}, "header_params": None, "footer_params": None, "page_setup": None}
        
        # --- 1. 提取正文 (保持不变) ---
        target_p = None
        max_len = 0
        for p in doc.paragraphs:
            if not p.style.name.startswith("Heading") and len(p.text.strip()) > max_len:
                target_p = p
                max_len = len(p.text.strip())
        if target_p:
            config["body_params"] = StyleResolver.extract_style_from_paragraph(target_p)
        
        # --- 2. 提取表格 (保持不变) ---
        if doc.tables:
            table_samples = []
            for table in doc.tables[:3]: 
                for row in table.rows[:3]: 
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if p.text.strip():
                                table_samples.append(json.dumps(StyleResolver.extract_style_from_paragraph(p), sort_keys=True))
            if table_samples:
                most_common = Counter(table_samples).most_common(1)[0][0]
                config["table_params"] = json.loads(most_common)
        
        # --- 3. [修复] 新增：提取图片对齐方式 ---
        img_alignments = []
        for p in doc.paragraphs:
            # 检查段落是否包含图片 (drawing 或 pict)
            if 'w:drawing' in p._element.xml or 'w:pict' in p._element.xml:
                # 优先获取段落直接对齐属性
                if p.alignment is not None:
                    # 将枚举值转换为字符串标识
                    if p.alignment == WD_ALIGN_PARAGRAPH.CENTER: img_alignments.append('CENTER')
                    elif p.alignment == WD_ALIGN_PARAGRAPH.RIGHT: img_alignments.append('RIGHT')
                    elif p.alignment == WD_ALIGN_PARAGRAPH.LEFT: img_alignments.append('LEFT')
                else:
                    # 尝试从 XML 获取 jc
                    jc = p._element.find(qn('w:jc'))
                    if jc is not None:
                        val = jc.get(qn('w:val'))
                        if val: img_alignments.append(val.upper())
        
        if img_alignments:
            # 统计出现最多的对齐方式
            common_align = Counter(img_alignments).most_common(1)[0][0]
            config["image_params"] = {"alignment": common_align}
        else:
            # 默认居中
            config["image_params"] = {"alignment": "CENTER"}

        # --- 4. 提取标题 (保持不变) ---
        for p in doc.paragraphs:
            if p.style.name.startswith("Heading") or re.match(r'Heading\s?\d', p.style.name):
                match = re.search(r'Heading\s?(\d)', p.style.name + p.style.style_id, re.IGNORECASE)
                if match:
                    level = int(match.group(1))
                    key = f"heading_{level}_params"
                    if key not in config["heading_params"]:
                        config["heading_params"][key] = StyleResolver.extract_style_from_paragraph(p)
        
        # --- 5. 提取页眉页脚与页边距 (保持不变) ---
        try:
            header = doc.sections[0].header
            if header.paragraphs:
                for hp in header.paragraphs:
                    if hp.text.strip():
                        h_data = {"text": hp.text.strip()}
                        align_map = {WD_ALIGN_PARAGRAPH.CENTER: 'CENTER', WD_ALIGN_PARAGRAPH.RIGHT: 'RIGHT', WD_ALIGN_PARAGRAPH.LEFT: 'LEFT'}
                        h_data["alignment"] = align_map.get(hp.alignment, "CENTER")
                        h_data.update(StyleResolver.extract_style_from_paragraph(hp))
                        config["header_params"] = h_data
                        break
        except: pass
        try:
            section = doc.sections[0]
            config["page_setup"] = {
                "margins_cm": {
                    "top": round(section.top_margin.cm, 2), "bottom": round(section.bottom_margin.cm, 2),
                    "left": round(section.left_margin.cm, 2), "right": round(section.right_margin.cm, 2)
                }
            }
        except: pass
        return config

class XmlStyleEngine:
    CHINESE_PT_MAP = {
        "初号": 42,
        "小初": 36,
        "一号": 26,
        "小一": 24,
        "二号": 22,
        "小二": 18,
        "三号": 16,
        "小三": 15,
        "四号": 14,
        "小四": 12,
        "五号": 10.5,
        "小五": 9,
        "六号": 7.5,
        "小六": 6.5,
        "七号": 5.5,
        "八号": 5,
    }

    CHINESE_FONT_MAP = {
        # 基础字体
        "黑体": "SimHei",
        "微软雅黑": "Microsoft YaHei",
        "宋体": "SimSun",
        "楷体": "KaiTi",
        "仿宋": "FangSong",
        # 华文字体系列
        "华文黑体": "STHeiti",
        "华文宋体": "STSong",
        "华文楷体": "STKaiti",
        "华文仿宋": "STFangsong",
        "华文细黑": "STXihei",
        "华文中宋": "STZhongsong",
        "华文行楷": "STXingkai",
        "华文新魏": "STXinwei",
        # 其他常用字体
        "隶书": "LiSu",
        "幼圆": "YouYuan",
        "方正姚体": "FZYaoti",
        "方正舒体": "FZShuti",
        "方正黑体": "FZHei",
        "方正宋体": "FZSong",
        # 微软系统字体
        "新宋体": "NSimSun",
        "新细明体": "PMingLiU",
        "细明体": "MingLiU",
    }

    @staticmethod
    def ensure_numbering_part(doc):
        try:
            if doc.part.numbering_part is None:
                pass
        except:
            num_xml = parse_xml(
                '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
            )
            from docx.parts.numbering import NumberingPart

            num_part = NumberingPart(
                doc.part.package.next_partname("/word/numbering%d.xml"),
                doc.part.content_type,
                num_xml,
                doc.part.package,
            )
            doc.part.relate_to(num_part, RT.NUMBERING)
        return doc.part.numbering_part._element

    @staticmethod
    def set_heading_style_to_paragraph(p, level):
        """【核弹级方法】绕过库封装，强制将段落绑定为 Heading X，绝对不会生成标题11"""
        pPr = p._element.get_or_add_pPr()
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            pStyle = OxmlElement("w:pStyle")
            pPr.append(pStyle)
        pStyle.set(qn("w:val"), f"Heading{level}")

    @staticmethod
    def get_or_create_style_xml(doc, level):
        """直接在 styles.xml 里抓取或捏造原生样式节点，无视中文乱码"""
        # 【修复点】：使用标准 API 获取 styles.xml 的根节点
        try:
            styles = doc.styles.element
        except Exception:
            return None

        style_id = f"Heading{level}"

        # 找找看有没有
        for style in styles.findall(qn("w:style")):
            if style.get(qn("w:styleId")) == style_id:
                return style

        # 纯空白文档？直接凭空捏一个标准的底层 Heading
        style = OxmlElement("w:style")
        style.set(qn("w:type"), "paragraph")
        style.set(qn("w:styleId"), style_id)
        name = OxmlElement("w:name")
        name.set(qn("w:val"), f"heading {level}")
        style.append(name)
        qFormat = OxmlElement("w:qFormat")
        style.append(qFormat)
        styles.append(style)
        return style

    @staticmethod
    def clean_heading_text(text):
        original = text.strip()
        pattern = r"^(?:第[一二三四五六七八九十零百千0-9]+[章节篇]|Part\s*\d+|[一二三四五六七八九十零]+[、\.]|\d+(?:\.\s*\d+)*[\.\s、]*|[\(（][一二三四五六七八九十零0-9]+[\)）]|(?:[a-zA-Z]\.)|[①-⑩])\s*"
        cleaned = re.sub(pattern, "", original).strip()
        return cleaned if cleaned else original

    @staticmethod
    def build_and_bind(doc, heading_params):
        if not heading_params: return
        numbering = XmlStyleEngine.ensure_numbering_part(doc)

        ab_ids = [int(ab.get(qn("w:abstractNumId"))) for ab in numbering.xpath("w:abstractNum")]
        num_ids = [int(n.get(qn("w:numId"))) for n in numbering.xpath("w:num")]
        abstract_num_id = max(ab_ids + [-1]) + 1
        num_id = max(num_ids + [0]) + 1

        abstractNum = OxmlElement("w:abstractNum")
        abstractNum.set(qn("w:abstractNumId"), str(abstract_num_id))
        multiLevelType = OxmlElement("w:multiLevelType")
        multiLevelType.set(qn("w:val"), "multilevel")
        abstractNum.append(multiLevelType)

        base_font = heading_params.get("heading_1_params", {}).get("font_name", "微软雅黑")

        for i in range(9):
            h_key = f"heading_{i + 1}_params"
            params = heading_params.get(h_key, {})
            if not params:
                params = {
                    "prefix_format": ".".join([f"{{A{j + 1}}}" for j in range(i + 1)]), 
                    "font_name": base_font, "font_size_pt": 12 - (i * 0.5) if i < 4 else 10,
                    "is_bold": False, "is_italic": False
                }

            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(i))
            start = OxmlElement("w:start")
            start.set(qn("w:val"), "1")
            lvl.append(start)

            fmt_str = params.get("prefix_format", "")
            if not fmt_str: fmt_str = "{C1}、" if i == 0 else ".".join([f"{{A{j + 1}}}" for j in range(i + 1)])
            if "第一章" in fmt_str or ("第" in fmt_str and "章" in fmt_str and "{" not in fmt_str): fmt_str = "第{C1}章"
            elif fmt_str == "一、": fmt_str = "{C1}、"
            elif "1.1.1" in fmt_str and "{" not in fmt_str: fmt_str = "{A1}.{A2}.{A3}"
            elif "1.1" in fmt_str and "{" not in fmt_str: fmt_str = "{A1}.{A2}"
            elif "1." in fmt_str and "{" not in fmt_str: fmt_str = "{A1}."

            num_fmt_val = "decimal"
            lvl_text_val = fmt_str
            if fmt_str == "0":
                num_fmt_val = "none"
                lvl_text_val = ""
            elif "{C" in fmt_str:
                num_fmt_val = "chineseCounting"
                lvl_text_val = re.sub(r"\{[CA](\d)\}", r"%\1", fmt_str)
            elif "{A" in fmt_str:
                num_fmt_val = "decimal"
                lvl_text_val = re.sub(r"\{[CA](\d)\}", r"%\1", fmt_str)

            numFmt = OxmlElement("w:numFmt")
            numFmt.set(qn("w:val"), num_fmt_val)
            lvl.append(numFmt)

            if i > 0: 
                isLgl = OxmlElement("w:isLgl")
                isLgl.set(qn("w:val"), "1")
                lvl.append(isLgl)

            lvlText = OxmlElement("w:lvlText")
            lvlText.set(qn("w:val"), lvl_text_val)
            lvl.append(lvlText)

            suff = OxmlElement("w:suff")
            suff.set(qn("w:val"), "space")
            lvl.append(suff)

            pStyle = OxmlElement("w:pStyle")
            pStyle.set(qn("w:val"), f"Heading{i + 1}")
            lvl.append(pStyle)

            rPr = OxmlElement("w:rPr")
            if params.get("font_name"):
                rFonts = OxmlElement("w:rFonts")
                rFonts.set(qn("w:eastAsia"), params["font_name"])
                rFonts.set(qn("w:ascii"), params["font_name"])
                rPr.append(rFonts)
            
            b = OxmlElement("w:b")
            b.set(qn("w:val"), "1" if params.get("is_bold") else "0")
            rPr.append(b)
            i_tag = OxmlElement("w:i")
            i_tag.set(qn("w:val"), "1" if params.get("is_italic") else "0")
            rPr.append(i_tag)

            lvl.append(rPr)
            abstractNum.append(lvl)

        nums = numbering.xpath("w:num")
        if nums: nums[0].addprevious(abstractNum)
        else: numbering.append(abstractNum)

        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(num_id))
        abId = OxmlElement("w:abstractNumId")
        abId.set(qn("w:val"), str(abstract_num_id))
        num.append(abId)
        numbering.append(num)

        # --- B. 构造 styles.xml ---
        for i in range(9):
            h_key = f"heading_{i + 1}_params"
            params = heading_params.get(h_key) or {}
            
            style_node = XmlStyleEngine.get_or_create_style_xml(doc, i + 1)
            if style_node is None: continue

            qFormat = style_node.find(qn("w:qFormat"))
            if qFormat is None: style_node.append(OxmlElement("w:qFormat"))
            uiPriority = style_node.find(qn("w:uiPriority"))
            if uiPriority is None:
                uiPriority = OxmlElement("w:uiPriority")
                style_node.append(uiPriority)
            uiPriority.set(qn("w:val"), str(i + 1))

            pPr = style_node.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                style_node.insert(0, pPr)

            outlineLvl = pPr.find(qn("w:outlineLvl"))
            if outlineLvl is not None: pPr.remove(outlineLvl)
            outlineLvl = OxmlElement("w:outlineLvl")
            outlineLvl.set(qn("w:val"), str(i))
            pPr.append(outlineLvl)

            numPr = pPr.find(qn("w:numPr"))
            if numPr is not None: pPr.remove(numPr)
            numPr = OxmlElement("w:numPr")
            ilvl = OxmlElement("w:ilvl")
            ilvl.set(qn("w:val"), str(i))
            nId = OxmlElement("w:numId")
            nId.set(qn("w:val"), str(num_id))
            numPr.append(ilvl)
            numPr.append(nId)
            pPr.append(numPr)

            ind = pPr.find(qn("w:ind"))
            if ind is not None: pPr.remove(ind)
            if params.get("indent_chars"):
                ind = OxmlElement("w:ind")
                ind.set(qn("w:firstLineChars"), str(int(float(params["indent_chars"]) * 100)))
                ind.set(qn("w:left"), "0")
                ind.set(qn("w:hanging"), "0")
                pPr.append(ind)

            # ================= 强力行距洗刷拦截 =================
            spacing = pPr.find(qn("w:spacing"))
            if spacing is not None: pPr.remove(spacing)
            spacing = OxmlElement("w:spacing")
            has_spacing = False
            
            def safe_num(v):
                if v is None: return None
                m = re.search(r"[\d\.]+", str(v))
                return float(m.group(0)) if m else None

            val_pt = safe_num(params.get("line_spacing_pt"))
            val_multi = safe_num(params.get("line_spacing"))
            line_spacing_rule = params.get("line_spacing_rule")  # 'exact', 'auto', 'atleast'

            # >=10 绝对是固定值磅数！
            if val_multi is not None and val_multi >= 10:
                val_pt = val_multi
                val_multi = None

            if val_pt is not None:
                # 磅值行距 (固定值或最小值)
                rule = line_spacing_rule.lower() if line_spacing_rule and line_spacing_rule.lower() in ('exact', 'atleast') else 'exact'
                spacing.set(qn("w:line"), str(int(val_pt * 20)))
                spacing.set(qn("w:lineRule"), rule)
                has_spacing = True
            elif val_multi is not None:
                # 倍数行距
                spacing.set(qn("w:line"), str(int(val_multi * 240)))
                spacing.set(qn("w:lineRule"), "auto")
                has_spacing = True

            if params.get("space_before_pt") is not None:
                spacing.set(qn("w:before"), str(int(safe_num(params["space_before_pt"]) * 20)))
                spacing.set(qn("w:beforeAutospacing"), "0")
                has_spacing = True
            if params.get("space_after_pt") is not None:
                spacing.set(qn("w:after"), str(int(safe_num(params["space_after_pt"]) * 20)))
                spacing.set(qn("w:afterAutospacing"), "0")
                has_spacing = True
            if has_spacing: pPr.append(spacing)
            # ==================================================

            jc = pPr.find(qn("w:jc"))
            if jc is not None: pPr.remove(jc)
            if params.get("alignment"):
                jc = OxmlElement("w:jc")
                jc.set(qn("w:val"), params["alignment"].lower())
                pPr.append(jc)

            rPr = style_node.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                style_node.append(rPr)

            if params.get("font_name"):
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is not None: rPr.remove(rFonts)
                rFonts = OxmlElement("w:rFonts")
                rFonts.set(qn("w:eastAsia"), params["font_name"])
                rFonts.set(qn("w:ascii"), params["font_name"])
                rFonts.set(qn("w:hAnsi"), params["font_name"])
                rPr.append(rFonts)

            fs = params.get("font_size_pt")
            if fs:
                if isinstance(fs, str) and fs in XmlStyleEngine.CHINESE_PT_MAP:
                    fs = XmlStyleEngine.CHINESE_PT_MAP[fs]
                fs_val = safe_num(fs)
                if fs_val:
                    sz_val = str(int(fs_val * 2))
                    for tag in ["w:sz", "w:szCs"]:
                        node = rPr.find(qn(tag))
                        if node is not None: rPr.remove(node)
                    sz = OxmlElement("w:sz")
                    sz.set(qn("w:val"), sz_val)
                    szCs = OxmlElement("w:szCs")
                    szCs.set(qn("w:val"), sz_val)
                    rPr.append(sz)
                    rPr.append(szCs)

            color_node = rPr.find(qn("w:color"))
            if color_node is not None: rPr.remove(color_node)
            color = OxmlElement("w:color")
            if params.get("color_rgb"):
                c = params["color_rgb"]
                color.set(qn("w:val"), f"{c[0]:02X}{c[1]:02X}{c[2]:02X}")
            else:
                color.set(qn("w:val"), "auto")
            rPr.append(color)

            # 【铁腕规则】：清洗系统默认加粗倾斜，注入 w:val="0"
            for tag in ["w:b", "w:bCs", "w:i", "w:iCs"]:
                node = rPr.find(qn(tag))
                if node is not None: rPr.remove(node)

            b = OxmlElement("w:b")
            bCs = OxmlElement("w:bCs")
            val_bold = "1" if params.get("is_bold") else "0"
            b.set(qn("w:val"), val_bold)
            bCs.set(qn("w:val"), val_bold)
            rPr.append(b)
            rPr.append(bCs)

            i_tag = OxmlElement("w:i")
            iCs = OxmlElement("w:iCs")
            val_italic = "1" if params.get("is_italic") else "0"
            i_tag.set(qn("w:val"), val_italic)
            iCs.set(qn("w:val"), val_italic)
            rPr.append(i_tag)
            rPr.append(iCs)



    @staticmethod
    def normalize_font_name(font_name):
        """标准化中文字体名称"""
        if not font_name:
            return None
        # 去除空格和特殊字符
        import re
        clean_name = re.sub(r'[^\w\u4e00-\u9fff]', '', font_name)
        # 映射到标准名称
        for key, value in XmlStyleEngine.CHINESE_FONT_MAP.items():
            if key in clean_name:
                return value
        return font_name

# ================== 2. 执行逻辑 ==================

def identify_paragraph_type(paragraph):
    # 1. 获取样式名称和ID
    style = paragraph.style
    style_id = style.style_id if style.style_id else ""
    style_name = style.name if style.name else ""
    
    # 2. 严格判定标题 (Heading 1-9)
    # 不依赖字体大小或加粗，只依赖 Word 的样式系统
    if style_name.startswith('Heading') or style_id.startswith('Heading'):
        return 'TITLE'
    if style_name.startswith('Title') or style_id.startswith('Title'):
        return 'TITLE'
        
    # 3. 判定列表 (List Paragraph)
    # 检查 xml 是否包含 numPr (自动编号/项目符号)
    try:
        if paragraph._element.pPr.find(qn('w:numPr')) is not None:
            text = paragraph.text.strip()
            if re.match(r'^\d+[\.\s、]', text):
                return 'BODY'
            return 'LIST'
    except: pass
    
    # 4. 辅助判定列表 (手动输入的符号)
    text = paragraph.text.strip()
    if re.match(r'^[\s]*[●•■◆\u2022\u25cf\u25a0\u25c6\-\*]', text): 
        return 'LIST'
    
    # 5. 其他所有情况，统统算作正文 (BODY)
    # 即使它被加粗了，只要 style 不是 Heading，它就是 BODY
    return 'BODY'

def nuke_paragraph_indent(paragraph):
    """彻底清除段落的缩进、间距配置，回归纯净状态"""
    paragraph.paragraph_format.first_line_indent = None
    paragraph.paragraph_format.left_indent = None
    paragraph.paragraph_format.right_indent = None
    
    # XML 层面暴力清除
    pPr = paragraph._element.get_or_add_pPr()
    # 清除缩进 w:ind
    ind = pPr.find(qn('w:ind'))
    if ind is not None: pPr.remove(ind)
    # 清除间距 w:spacing (防止段前段后干扰)
    spacing = pPr.find(qn('w:spacing'))
    if spacing is not None: pPr.remove(spacing)
    # 清除对齐 w:jc
    jc = pPr.find(qn('w:jc'))
    if jc is not None: pPr.remove(jc)
# ================= 辅助工具：样式吸管与Field =================

def add_field(run, field_code):
    """
    在Run中插入Word域代码 (用于页码、目录等)
    核心修复：正确设置 xml:space 属性，防止域代码失效
    """
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    
    instrText = OxmlElement('w:instrText')
    # 关键：必须设置 xml:space="preserve"，否则 Word 可能会吞掉 field_code 里的空格
    instrText.set(qn('xml:space'), 'preserve') 
    instrText.text = field_code
    
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    
    run._element.append(fldChar1)
    run._element.append(instrText)
    run._element.append(fldChar2)
    run._element.append(fldChar3)

def extract_run_style(paragraph):
    """样式吸管：从段落中吸取现有的字体、颜色、大小、加粗等信息"""
    style_data = {}
    if not paragraph or not paragraph.runs:
        return style_data
    
    # 默认取第一个非空Run的样式作为基准
    target_run = None
    for run in paragraph.runs:
        if run.text.strip():
            target_run = run
            break
    if not target_run and paragraph.runs: target_run = paragraph.runs[0]
    
    if target_run:
        # 1. 字体
        if target_run.font.name:
            style_data['font_name'] = target_run.font.name
        else:
            # 尝试从xml获取
            rPr = target_run._element.rPr
            if rPr is not None:
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is not None:
                    style_data['font_name'] = rFonts.get(qn('w:eastAsia')) or rFonts.get(qn('w:ascii'))

        # 2. 字号
        if target_run.font.size:
            style_data['font_size_pt'] = target_run.font.size.pt
            
        # 3. 颜色
        if target_run.font.color and target_run.font.color.rgb:
            style_data['color_rgb'] = [target_run.font.color.rgb[0], target_run.font.color.rgb[1], target_run.font.color.rgb[2]]
            
        # 4. 加粗/斜体
        if target_run.bold is not None: style_data['is_bold'] = target_run.bold
        if target_run.italic is not None: style_data['is_italic'] = target_run.italic
        
    # 5. 对齐 (段落级)
    align_map_rev = {WD_ALIGN_PARAGRAPH.LEFT: 'LEFT', WD_ALIGN_PARAGRAPH.CENTER: 'CENTER', WD_ALIGN_PARAGRAPH.RIGHT: 'RIGHT'}
    if paragraph.alignment in align_map_rev:
        style_data['alignment'] = align_map_rev[paragraph.alignment]
        
    return style_data

def apply_style(paragraph, params, protect_indent=False, force_indent_zero=False):
    if not params: return
    if params.get('text'): paragraph.text = params['text']

    # --- 1. 字体处理 (Runs) ---
    if not paragraph.runs and (params.get('font_name') or params.get('font_size_pt')):
        paragraph.add_run()

    for run in paragraph.runs:
        if params.get('font_name'):
            run.font.name = params['font_name']
            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.get_or_add_rFonts()
            rFonts.set(qn('w:eastAsia'), params['font_name'])
            rFonts.set(qn('w:ascii'), params['font_name'])
            rFonts.set(qn('w:hAnsi'), params['font_name'])
            rFonts.set(qn('w:hint'), 'eastAsia')
            
        if params.get('font_size_pt'):
            try: 
                fs = params['font_size_pt']
                # 【修复】兼容中文老式字号（如 "小四", "五号"）转换为具体的 pt 磅值
                if isinstance(fs, str) and fs in XmlStyleEngine.CHINESE_PT_MAP:
                    fs = XmlStyleEngine.CHINESE_PT_MAP[fs]
                run.font.size = Pt(float(fs))
            except: pass
            
        if params.get('color_rgb') and isinstance(params['color_rgb'], list):
            try: run.font.color.rgb = RGBColor(*params['color_rgb'])
            except: pass
        
        val_bold = params.get('is_bold')
        if val_bold is not None:
            run.bold = val_bold
            rPr = run._element.get_or_add_rPr()
            # 清除复杂脚本加粗，防止冲突
            bCs = rPr.find(qn('w:bCs'))
            if bCs is not None: rPr.remove(bCs)

        if params.get('is_italic') is not None: run.italic = params['is_italic']

    # --- 2. 缩进 (Indentation) [核心修复: 增加悬挂缩进支持] ---
    if force_indent_zero:
        nuke_paragraph_indent(paragraph)
    elif not protect_indent:
        pPr = paragraph._element.get_or_add_pPr()
        
        # 1. 处理首行缩进
        if params.get('indent_chars') is not None:
            try:
                val = float(params['indent_chars'])
                ind = pPr.find(qn('w:ind'))
                if ind is None:
                    ind = OxmlElement('w:ind')
                    pPr.append(ind)
                
                if qn('w:firstLine') in ind.attrib: del ind.attrib[qn('w:firstLine')]
                if qn('w:hanging') in ind.attrib: del ind.attrib[qn('w:hanging')]
                if qn('w:hangingChars') in ind.attrib: del ind.attrib[qn('w:hangingChars')]

                if val != 0:
                    ind.set(qn('w:firstLineChars'), str(int(val * 100)))
                else:
                    if qn('w:firstLineChars') in ind.attrib: del ind.attrib[qn('w:firstLineChars')]
            except: pass

        # 2. 处理悬挂缩进
        if params.get('hanging_chars') is not None:
            try:
                val = float(params['hanging_chars'])
                ind = pPr.find(qn('w:ind'))
                if ind is None:
                    ind = OxmlElement('w:ind')
                    pPr.append(ind)
                
                if qn('w:hanging') in ind.attrib: del ind.attrib[qn('w:hanging')]
                if qn('w:firstLine') in ind.attrib: del ind.attrib[qn('w:firstLine')]
                if qn('w:firstLineChars') in ind.attrib: del ind.attrib[qn('w:firstLineChars')]

                if val != 0:
                    ind.set(qn('w:hangingChars'), str(int(val * 100)))
                    # 在 Word 中，悬挂缩进必须配合左缩进一起使用才能生效
                    ind.set(qn('w:leftChars'), str(int(val * 100)))
                else:
                    if qn('w:hangingChars') in ind.attrib: del ind.attrib[qn('w:hangingChars')]
                    if qn('w:leftChars') in ind.attrib: del ind.attrib[qn('w:leftChars')]
            except: pass

    # --- 3. 对齐 (Alignment) ---
    if params.get('alignment'):
        align_map = {'LEFT': WD_ALIGN_PARAGRAPH.LEFT, 'CENTER': WD_ALIGN_PARAGRAPH.CENTER, 'RIGHT': WD_ALIGN_PARAGRAPH.RIGHT}
        target = align_map.get(params['alignment'])
        if target: 
            paragraph.alignment = target
            pPr = paragraph._element.get_or_add_pPr()
            jc = pPr.find(qn('w:jc'))
            if jc is None:
                jc = OxmlElement('w:jc')
                pPr.append(jc)
            jc.set(qn('w:val'), params['alignment'].lower())

    # --- 4. 间距 (Spacing) ---
    pPr = paragraph._element.get_or_add_pPr()
    spacing = pPr.find(qn('w:spacing'))
    if spacing is None:
        spacing = OxmlElement('w:spacing')
        pPr.append(spacing)
    
    # 行距 (支持倍数、固定值、最小值)
    line_spacing = params.get('line_spacing')
    line_spacing_pt = params.get('line_spacing_pt')
    line_spacing_rule = params.get('line_spacing_rule')  # 'exact', 'auto', 'atleast'

    # 清除现有的行距设置
    if 'w:line' in spacing.attrib: del spacing.attrib['w:line']
    if 'w:lineRule' in spacing.attrib: del spacing.attrib['w:lineRule']

    if line_spacing_pt is not None:
        # 磅值行距 (固定值或最小值)
        if line_spacing_rule and line_spacing_rule.lower() in ('exact', 'atleast'):
            rule = line_spacing_rule.lower()
        else:
            rule = 'exact'
        spacing.set(qn('w:line'), str(int(float(line_spacing_pt) * 20)))
        spacing.set(qn('w:lineRule'), rule)
    elif line_spacing is not None:
        # 倍数行距
        spacing.set(qn('w:line'), str(int(float(line_spacing) * 240)))
        spacing.set(qn('w:lineRule'), 'auto')
    
    # 【段前设置】
    space_before_pt = params.get('space_before_pt')
    space_before_lines = params.get('space_before_lines')
    
    if space_before_pt is not None:
        # 设置磅值 (1磅 = 20 twips)
        spacing.set(qn('w:before'), str(int(float(space_before_pt) * 20)))
        # 必须清除行数设置，否则磅值可能不生效
        if qn('w:beforeLines') in spacing.attrib: spacing.attrib.pop(qn('w:beforeLines'))
        spacing.set(qn('w:beforeAutospacing'), '0')
    elif space_before_lines is not None:
        # 设置行数 (1行 = 100 磅值单位)
        spacing.set(qn('w:beforeLines'), str(int(float(space_before_lines) * 100)))
        if qn('w:before') in spacing.attrib: spacing.attrib.pop(qn('w:before'))
        spacing.set(qn('w:beforeAutospacing'), '0')

    # 【段后设置】
    space_after_pt = params.get('space_after_pt')
    space_after_lines = params.get('space_after_lines')
    
    if space_after_pt is not None:
        # 设置磅值
        spacing.set(qn('w:after'), str(int(float(space_after_pt) * 20)))
        # 必须清除行数设置
        if qn('w:afterLines') in spacing.attrib: spacing.attrib.pop(qn('w:afterLines'))
        spacing.set(qn('w:afterAutospacing'), '0')
    elif space_after_lines is not None:
        # 设置行数
        spacing.set(qn('w:afterLines'), str(int(float(space_after_lines) * 100)))
        if qn('w:after') in spacing.attrib: spacing.attrib.pop(qn('w:after'))
        spacing.set(qn('w:afterAutospacing'), '0')

def process_smart_structure(doc, struct_rules, heading_params_map=None):
    if not struct_rules: return 0
    count = 0
    
    # 优先级排序：长匹配优先
    struct_rules = sorted(struct_rules, key=lambda x: len(x.get('source_pattern', '')), reverse=True)
    
    patterns_db = {
        
        'digit_1': r'^(?!(?:19|20)\d{2}(?:[.\s、/]|$))(\d+)(?![.\d])[.\s、/]+(.*)',
        'digit_1_1': r'^(\d+\.\d+)(?![.\d])[\.\s、]*(.*)', 
        'digit_1_1_1': r'^(\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)', 
        'digit_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'digit_1_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'digit_1_1_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'digit_1_1_1_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'digit_1_1_1_1_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'digit_1_1_1_1_1_1_1_1_1': r'^(\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+\.\d+)(?![.\d])[\.\s、]*(.*)',
        'chinese_1': r'^([一二三四五六七八九十]+、)\s*(.*)', 
        'chinese_chapter': r'^(第[一二三四五六七八九十0-9]+[章节篇])\s*(.*)', 
        'brackets_cn': r'^([\(\（][一二三四五六七八九十]+[\)\）])、?\s*(.*)',
        'brackets_num': r'^([\(\（]\d+[\)\）])\s*(.*)'
    }

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text or p.style.name.startswith("Heading"): continue
        
        for rule in struct_rules:
            source_pattern = rule.get('source_pattern')
            target_level = int(rule.get('target_level', 0))
            if target_level == 0 or source_pattern not in patterns_db: continue

            match = re.match(patterns_db[source_pattern], text)
            if match:
                # 二次校验：如果是 digit_1 且数字过大，判定为非标题（年份/数据）
                if source_pattern == 'digit_1':
                    try:
                        val = int(match.group(1))
                        if val > 200: continue # 过滤年份和异常大数据
                    except: pass

                p.text = match.group(2).strip()
                p.style = f'Heading {target_level}'
                nuke_paragraph_indent(p)
                if heading_params_map:
                    h_key = f"heading_{target_level}_params"
                    if heading_params_map.get(h_key):
                        apply_style(p, heading_params_map[h_key], protect_indent=True)
                count += 1
                break 
    return count



def process_pattern_rules(doc, pattern_rules, heading_params_map=None):
    """
    模式驱动的子标题/多级列表识别。
    由 AI 返回的 pattern_rules 描述“在哪个父标题下，哪些满足特征的段落要升格为几级标题”。
    当前实现聚焦于文本正则 + 父标题范围，依赖模板中对 Heading 级别的多级列表设置来呈现编号。
    """
    if not pattern_rules:
        return 0
    total = 0

    # 预构建 Heading 索引，加速按父标题定位范围
    heading_index = []
    for idx, p in enumerate(doc.paragraphs):
        style = getattr(p, "style", None)
        if not style:
            continue
        style_name = style.name or ""
        style_id = style.style_id or ""
        if style_name.startswith("Heading") or style_id.startswith("Heading"):
            m = re.search(r"Heading\s?(\d)", style_id + style_name, re.IGNORECASE)
            if not m:
                continue
            level = int(m.group(1))
            heading_index.append({
                "index": idx,
                "level": level,
                "text": p.text.strip()
            })

    def _normalize(s):
        return re.sub(r"\s+", "", s or "")

    def _find_ranges(scope):
        """
        根据 scope 定位生效范围：
        - 如提供 parent_heading_text + parent_level，则在所有匹配的父标题下生效；
        - 否则回退为整篇文档。
        返回 [(start, end), ...] 区间，end 为排他上界。
        """
        parent_text = scope.get("parent_heading_text")
        parent_level = scope.get("parent_level")
        ranges = []
        if parent_text and parent_level and heading_index:
            norm_target = _normalize(parent_text)
            for i, h in enumerate(heading_index):
                if h["level"] != int(parent_level):
                    continue
                if norm_target not in _normalize(h["text"]):
                    continue
                start = h["index"] + 1
                end = len(doc.paragraphs)
                for h2 in heading_index[i + 1:]:
                    if h2["level"] <= h["level"]:
                        end = h2["index"]
                        break
                if start < end:
                    ranges.append((start, end))
        if not ranges:
            ranges.append((0, len(doc.paragraphs)))
        return ranges

    for rule in pattern_rules:
        scope = rule.get("scope") or {}
        match_cfg = rule.get("match") or {}
        action = rule.get("action") or {}

        text_regex = match_cfg.get("text_regex")
        if not text_regex:
            continue
        try:
            pattern = re.compile(text_regex)
        except Exception:
            continue

        target_level = action.get("target_level")
        if not target_level:
            continue
        try:
            target_level = int(target_level)
        except Exception:
            continue

        target_type = (action.get("target_type") or "heading").lower()
        use_heading = target_type in ("heading", "both")
        keep_prefix = bool(action.get("keep_prefix", False))

        ranges = _find_ranges(scope)

        for start, end in ranges:
            for i in range(start, end):
                p = doc.paragraphs[i]
                text = p.text.strip()
                if not text:
                    continue
                m = pattern.match(text)
                if not m:
                    continue

                new_text = text
                # 约定：若不保留前缀且存在捕获分组，则取最后一个分组作为正文
                if not keep_prefix and m.lastindex:
                    new_text = m.group(m.lastindex).strip()

                if use_heading:
                    p.text = new_text
                    p.style = f'Heading {target_level}'
                    nuke_paragraph_indent(p)
                    if heading_params_map:
                        h_key = f"heading_{target_level}_params"
                        if heading_params_map.get(h_key):
                            apply_style(p, heading_params_map[h_key], protect_indent=True)

                total += 1

    return total

# ================== 段落精准修改功能 ==================

def _get_native_numbering(paragraph):
    """
    从 Word XML 中读取段落的原生编号
    Word 原生编号存储在 numbering.xml 中，需要追踪计数器
    """
    try:
        # 首先尝试从文本开头提取（有些文档编号在文本中）
        text = paragraph.text.strip()

        # 多级编号 (1.1, 1.2, 1.1.1 等)
        m = re.match(r'^(\d+(?:\.\d+)+)(?:[\s、\.]+|$)', text)
        if m:
            return m.group(1)

        # 中文括号编号 （一）、（二）等
        m = re.match(r'^[（\(]([一二三四五六七八九十]+)[）\)]', text)
        if m:
            chinese_to_num = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
                             '六': '6', '七': '7', '八': '8', '九': '9', '十': '10'}
            cn_num = m.group(1)
            if cn_num in chinese_to_num:
                return chinese_to_num[cn_num]

        # 第一章、第二章 等
        m = re.match(r'^第([一二三四五六七八九十\d]+)[章节篇部分]', text)
        if m:
            chinese_num_map = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
                              '六': '6', '七': '7', '八': '8', '九': '9', '十': '10'}
            num_str = m.group(1)
            if num_str in chinese_num_map:
                return chinese_num_map[num_str]
            return num_str

        # 一、二、 等
        m = re.match(r'^([一二三四五六七八九十\d]+)[、]', text)
        if m:
            chinese_num_map = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
                              '六': '6', '七': '7', '八': '8', '九': '9', '十': '10'}
            num_str = m.group(1)
            if num_str in chinese_num_map:
                return chinese_num_map[num_str]
            return num_str

        # 尝试从 Word XML 读取原生编号
        pPr = paragraph._element.pPr
        if pPr is not None:
            numPr = pPr.find(qn('w:numPr'))
            if numPr is not None:
                # 获取 numId 和 ilvl
                numId_elem = numPr.find(qn('w:numId'))
                ilvl_elem = numPr.find(qn('w:ilvl'))

                if numId_elem is not None:
                    numId = numId_elem.get(qn('w:val'))
                    ilvl = '0'
                    if ilvl_elem is not None:
                        ilvl = ilvl_elem.get(qn('w:val'))

                    print(f"[DEBUG] 发现 numPr: numId={numId}, ilvl={ilvl}")
                    return f"_num_{numId}_{ilvl}"  # 临时标识，后续处理

        return None
    except Exception as e:
        print(f"[DEBUG] _get_native_numbering error: {e}")
        return None


def _build_heading_index(doc):
    """
    构建标题索引，用于按标题范围定位段落
    自动根据标题顺序计算编号（适用于无显式编号的文档）
    """
    heading_index = []
    # 追踪各级标题计数器
    level_counters = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0}

    for idx, p in enumerate(doc.paragraphs):
        style = getattr(p, "style", None)
        if not style:
            continue
        style_name = style.name or ""
        style_id = style.style_id or ""
        if style_name.startswith("Heading") or style_id.startswith("Heading"):
            m = re.search(r"Heading\s?(\d)", style_id + style_name, re.IGNORECASE)
            if m:
                level = int(m.group(1))
                text = p.text.strip()

                # 尝试从文本提取编号
                text_num, has_num = _extract_chapter_number(text)
                native_number = text_num if has_num else None

                # 如果文本中没有编号，尝试从 XML 获取
                if not native_number:
                    pPr = p._element.pPr
                    if pPr is not None:
                        numPr = pPr.find(qn('w:numPr'))
                        if numPr is not None:
                            numId_elem = numPr.find(qn('w:numId'))
                            ilvl_elem = numPr.find(qn('w:ilvl'))

                            if numId_elem is not None:
                                numId = numId_elem.get(qn('w:val'))
                                ilvl = level - 1  # Word 的 ilvl 从 0 开始
                                if ilvl_elem is not None:
                                    ilvl = int(ilvl_elem.get(qn('w:val')))

                                # 初始化计数器
                                if numId not in level_counters:
                                    level_counters[numId] = {}

                                # 更新计数器
                                level_counters[numId][ilvl] = level_counters[numId].get(ilvl, 0) + 1

                                # 重置下级计数器
                                for l in range(ilvl + 1, 10):
                                    level_counters[numId][l] = 0

                                # 构建多级编号
                                parts = []
                                for l in range(ilvl + 1):
                                    cnt = level_counters[numId].get(l, 0)
                                    parts.append(str(cnt))
                                native_number = '.'.join(parts)

                # 如果仍没有编号，根据标题级别自动计算
                if not native_number:
                    # 更新当前级别计数器
                    level_counters[level] += 1
                    # 重置下级计数器
                    for l in range(level + 1, 7):
                        level_counters[l] = 0

                    # 构建编号
                    if level == 1:
                        native_number = str(level_counters[1])
                    else:
                        parts = []
                        for l in range(1, level + 1):
                            parts.append(str(level_counters[l]))
                        native_number = '.'.join(parts)

                print(f"[DEBUG] 标题 index={idx}, level={level}, native={native_number}, text='{text[:25]}'")

                heading_index.append({
                    "index": idx,
                    "level": level,
                    "text": text,
                    "native_number": native_number
                })

    print(f"[DEBUG] _build_heading_index 结果:")
    for h in heading_index:
        print(f"  - index={h['index']}, level={h['level']}, native={h['native_number']}, text='{h['text'][:25]}'")
    return heading_index

def _normalize_text(s):
    """标准化文本，去除空白"""
    return re.sub(r"\s+", "", s or "")

def _chinese_num_to_arabic(text):
    """将中文数字转换为阿拉伯数字"""
    chinese_num_map = {
        '零': '0', '一': '1', '二': '2', '三': '3', '四': '4',
        '五': '5', '六': '6', '七': '7', '八': '8', '九': '9', '十': '10',
        '十一': '11', '十二': '12', '十三': '13', '十四': '14', '十五': '15',
        '十六': '16', '十七': '17', '十八': '18', '十九': '19', '二十': '20'
    }
    result = text
    for cn, ar in chinese_num_map.items():
        result = result.replace(cn, ar)
    return result

def _extract_chapter_number(text):
    """
    从标题文本中提取章节编号（支持多级编号）
    支持格式：
    - "第一章" / "第1章" → "1"
    - "一、" / "1、" → "1"
    - "1.1" / "1.1." / "1.1、" → "1.1"
    - "1.1.1" → "1.1.1"
    - "第1.1节" → "1.1"
    - "（一）" / "（二）" → "1" / "2"
    返回: (编号字符串, 是否匹配) 或 (None, False)
    """
    text = _normalize_text(text)

    # 模式1: 多级编号 (1.1, 1.1.1 等) - 后面可以没有字符
    m = re.match(r'^(\d+(?:\.\d+)+)(?:[、.\s]|$)', text)
    if m:
        return m.group(1), True

    # 模式2: 第X.Y节 (如 第1.1节)
    m = re.match(r'第(\d+(?:\.\d+)*)[节条款]', text)
    if m:
        return m.group(1), True

    # 模式3: 第X章/第X节 (支持中文和阿拉伯数字)
    m = re.match(r'第([一二三四五六七八九十\d]+)[章节篇部分]', text)
    if m:
        num = _chinese_num_to_arabic(m.group(1))
        return num, True

    # 模式4: 中文括号编号 （一）、（二）等
    chinese_bracket_map = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
                           '六': '6', '七': '7', '八': '8', '九': '9', '十': '10'}
    m = re.match(r'^[（\(]([一二三四五六七八九十]+)[）\)]', text)
    if m:
        cn_num = m.group(1)
        if cn_num in chinese_bracket_map:
            return chinese_bracket_map[cn_num], True

    # 模式5: X、 或 X. (顿号或点号开头，单级编号)
    m = re.match(r'^([一二三四五六七八九十\d]+)[、.\s]', text)
    if m:
        num = _chinese_num_to_arabic(m.group(1))
        return num, True

    # 模式6: 纯数字开头（单独的数字）
    m = re.match(r'^(\d+)(?:[、.\s]|$)', text)
    if m:
        return m.group(1), True

    return None, False

def _heading_match(user_input, heading_text, native_number=None):
    """
    智能匹配用户输入与标题文本
    优先使用原生编号匹配（最可靠）
    - "1.1" → 匹配原生编号 "1.1"
    - "第一章" → 匹配原生编号 "1"
    """
    user_norm = _normalize_text(user_input)
    heading_norm = _normalize_text(heading_text)

    # 提取用户输入的编号
    user_num, user_has_num = _extract_chapter_number(user_input)

    print(f"[DEBUG] _heading_match: '{user_input}' vs '{heading_text[:30]}' native={native_number}")

    # 优先使用原生编号匹配（这是最可靠的方式）
    if user_has_num and native_number:
        result = str(user_num) == str(native_number)
        print(f"  - 原生编号匹配: '{user_num}' == '{native_number}' -> {result}")
        return result

    # 备用：从标题文本提取编号进行匹配
    heading_num, heading_has_num = _extract_chapter_number(heading_text)

    if user_has_num and heading_has_num:
        user_is_multi = '.' in str(user_num)
        heading_is_multi = '.' in str(heading_num)

        if user_is_multi or heading_is_multi:
            return user_num == heading_num
        else:
            return user_num == heading_num

    # 直接包含匹配
    if user_norm in heading_norm:
        return True

    print(f"  - 匹配失败")
    return False

def _find_ranges_by_heading(heading_index, parent_text, parent_level, total_paragraphs):
    """
    根据父标题定位生效范围，返回 [(start, end), ...] 区间
    范围规则：从匹配标题的下一段开始，到下一个【同级别】标题为止
    注意：如果没有匹配到标题，返回空列表（不修改任何内容）
    """
    ranges = []

    print(f"[DEBUG] _find_ranges_by_heading: parent_text='{parent_text}', parent_level={parent_level}")

    if parent_text and heading_index:
        for i, h in enumerate(heading_index):
            # 如果指定了 parent_level，则严格匹配级别
            if parent_level is not None and h["level"] != int(parent_level):
                continue
            # 使用智能匹配，传入原生编号
            native_num = h.get("native_number")
            if not _heading_match(parent_text, h["text"], native_number=native_num):
                continue

            start = h["index"] + 1  # 从标题的下一个段落开始
            end = total_paragraphs

            # 查找下一个【同级别】或【更高级别】标题作为结束点
            for h2 in heading_index[i + 1:]:
                if h2["level"] <= h["level"]:  # 同级别或更高级别标题
                    end = h2["index"]
                    break

            print(f"  - 匹配成功! 标题: '{h['text'][:30]}', 范围: [{start}, {end})")
            if start < end:
                ranges.append((start, end))

    # 如果没有匹配到任何标题，返回空列表（不修改全文）
    if not ranges:
        print(f"  - 未找到匹配的标题，返回空范围")

    print(f"  - 最终范围: {ranges}")
    return ranges

def _locate_paragraphs(doc, locate_cfg, heading_index):
    """
    根据 locate 配置返回目标段落的索引列表

    参数:
        doc: Document 对象
        locate_cfg: dict - 定位配置
        heading_index: list - 标题索引

    返回: list[int] - 段落索引列表 (0-based)
    """
    target_indices = []

    # 方式一：按段落序号
    if "by_index" in locate_cfg:
        index_cfg = locate_cfg["by_index"]
        start = index_cfg.get("start", 1) - 1  # 转为 0-based
        end = index_cfg.get("end")  # end 是 1-based 的排他上界

        if end is None:
            end = start + 1
        else:
            end = end  # 用户输入的 end 已经是 1-based 的排他上界

        for i in range(start, min(end, len(doc.paragraphs))):
            target_indices.append(i)

    # 方式二：按关键词匹配
    elif "by_keyword" in locate_cfg:
        keyword_cfg = locate_cfg["by_keyword"]
        text = keyword_cfg.get("text", "")
        match_type = keyword_cfg.get("match_type", "contains")

        for idx, p in enumerate(doc.paragraphs):
            if match_type == "contains" and text in p.text:
                target_indices.append(idx)
            elif match_type == "exact" and p.text.strip() == text:
                target_indices.append(idx)
            elif match_type == "regex":
                try:
                    if re.search(text, p.text):
                        target_indices.append(idx)
                except:
                    pass

    # 方式三：按标题范围定位
    elif "by_heading" in locate_cfg:
        heading_cfg = locate_cfg["by_heading"]
        parent_text = heading_cfg.get("parent_heading_text")
        parent_level = heading_cfg.get("parent_level")
        relative_pos = heading_cfg.get("relative_position")  # 可能为 None

        # 确保 parent_level 有效
        if parent_level is not None:
            parent_level = int(parent_level)

        # 复用 _find_ranges_by_heading 逻辑
        ranges = _find_ranges_by_heading(heading_index, parent_text, parent_level, len(doc.paragraphs))

        if relative_pos is not None:
            # 指定了具体位置，只修改该段落
            relative_pos = int(relative_pos)
            for start, end in ranges:
                target_idx = start + relative_pos - 1  # relative_position 是 1-based，转为 0-based
                if start <= target_idx < end:
                    target_indices.append(target_idx)
        else:
            # 未指定具体位置，修改整个范围内的所有段落
            for start, end in ranges:
                for idx in range(start, end):
                    target_indices.append(idx)

    return target_indices

def _apply_text_action(paragraph, text_action):
    """应用文本操作到段落"""
    if not text_action:
        return

    action_type = text_action.get("type", "replace")

    # 局部替换优先
    partial = text_action.get("partial_replace")
    if partial:
        find_text = partial.get("find", "")
        replace_with = partial.get("replace_with", "")
        if find_text:
            # 保留原有样式，只替换文本
            for run in paragraph.runs:
                if find_text in run.text:
                    run.text = run.text.replace(find_text, replace_with)
            # 如果 runs 中没找到，尝试整体替换
            if find_text in paragraph.text and find_text not in "".join([r.text for r in paragraph.runs]):
                paragraph.text = paragraph.text.replace(find_text, replace_with)
        return

    content = text_action.get("content", "")

    if action_type == "replace":
        # 完全替换段落文本
        paragraph.text = content
    elif action_type == "append":
        # 追加到末尾
        paragraph.text = paragraph.text + content
    elif action_type == "prepend":
        # 插入到开头
        paragraph.text = content + paragraph.text
    elif action_type == "delete":
        # 删除内容（清空段落）
        paragraph.text = ""

def process_paragraph_modifications(doc, paragraph_modifications):
    """
    处理指定段落的修改操作

    参数:
        doc: Document 对象
        paragraph_modifications: list[dict] - AI 返回的修改指令列表

    返回:
        int - 成功修改的段落数量
    """
    if not paragraph_modifications:
        return 0

    total_modified = 0

    # 构建标题索引（用于按标题范围定位）
    heading_index = _build_heading_index(doc)

    # 构建表格段落索引集合（用于排除表格内的段落）
    table_paragraph_indices = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    # 找到该段落在 doc.paragraphs 中的索引
                    for idx, doc_p in enumerate(doc.paragraphs):
                        if doc_p._element is p._element:
                            table_paragraph_indices.add(idx)
                            break

    print(f"[DEBUG] 表格段落索引: {table_paragraph_indices}")

    for mod in paragraph_modifications:
        locate_cfg = mod.get("locate", {})
        modify_cfg = mod.get("modify", {})

        if not locate_cfg or not modify_cfg:
            continue

        # Step 1: 根据 locate 配置定位目标段落
        target_indices = _locate_paragraphs(doc, locate_cfg, heading_index)

        if not target_indices:
            continue

        # Step 2: 对每个目标段落执行修改
        for idx in target_indices:
            if idx >= len(doc.paragraphs):
                continue

            p = doc.paragraphs[idx]

            # 排除标题段落
            style_name = getattr(p.style, "name", "") or ""
            if style_name.startswith("Heading") or style_name.startswith("标题"):
                print(f"[DEBUG] 跳过标题段落: idx={idx}, style={style_name}")
                continue

            # 排除表格内的段落
            if idx in table_paragraph_indices:
                print(f"[DEBUG] 跳过表格段落: idx={idx}")
                continue

            # 2.1 文本内容修改
            text_action = modify_cfg.get("text_action")
            if text_action:
                _apply_text_action(p, text_action)

            # 2.2 段落样式修改（复用 apply_style）
            style_params = modify_cfg.get("style")
            if style_params:
                apply_style(p, style_params, protect_indent=True)

            # 2.3 段落格式修改（复用 apply_style）
            format_params = modify_cfg.get("format")
            if format_params:
                apply_style(p, format_params, protect_indent=False)

            total_modified += 1

    return total_modified

def process_content_style(doc, all_params):
    counts = {'BODY': 0, 'LIST': 0, 'IMG': 0, 'TITLE': 0}
    body_params = all_params.get('body_params')
    list_params = all_params.get('list_params')
    image_params = all_params.get('image_params')
    heading_params = all_params.get('heading_params', {})
    heading_structure = all_params.get('heading_structure')

    # 【核心修复】：只要有标题参数，无论是不是新文档，必须强制执行底层样式池的重构！
    if heading_params:
        for key in heading_params:
            if "params" in key:
                if "prefix_format" not in heading_params[key] or not heading_params[key].get("prefix_format"):
                    heading_params[key]["prefix_format"] = "0"
        XmlStyleEngine.build_and_bind(doc, heading_params)

    is_blank_doc = True
    for p in doc.paragraphs:
        if p.text.strip() or "w:drawing" in p._element.xml or "w:pict" in p._element.xml:
            is_blank_doc = False
            break

    if is_blank_doc and heading_structure:
        counts['TITLE'] = generate_heading_structure(doc, heading_structure, heading_params)
        return counts

    # 洗刷现有段落
    for p in doc.paragraphs:
        xml = p._element.xml

        # [核心修复] 图片段落的隔离保护
        if 'w:drawing' in xml or 'w:pict' in xml:
            # 只有当 image_params 显式包含 alignment 时，才进行修改
            # 如果 Step 3 中 AI 返回的 image_params 为 null，这里直接跳过
            if image_params and image_params.get('alignment'):
                # 只有确认要改图片时，才清除缩进
                nuke_paragraph_indent(p)

                align_str = image_params.get('alignment', 'CENTER').upper()
                align_map = {'LEFT': WD_ALIGN_PARAGRAPH.LEFT, 'CENTER': WD_ALIGN_PARAGRAPH.CENTER, 'RIGHT': WD_ALIGN_PARAGRAPH.RIGHT}
                target = align_map.get(align_str, WD_ALIGN_PARAGRAPH.CENTER)

                p.alignment = target
                # 强制写入 XML 对齐
                pPr = p._element.get_or_add_pPr()
                jc = pPr.find(qn('w:jc'))
                if jc is None:
                    jc = OxmlElement('w:jc')
                    pPr.append(jc)
                jc.set(qn('w:val'), align_str.lower())

                counts['IMG'] += 1

            # [重要] 无论是否修改了图片，只要包含图片，就立即 continue
            # 防止后续的 BODY 样式（如字体颜色、首行缩进）误伤图片
            continue

        p_type = identify_paragraph_type(p)
        if p_type == 'TITLE':
            match = re.search(r'Heading\s?(\d)', p.style.style_id, re.IGNORECASE)
            if match:
                level = int(match.group(1))
                h_key = f"heading_{level}_params"
                if heading_params.get(h_key):
                    # 清理标题文本中的编号前缀
                    clean_text = XmlStyleEngine.clean_heading_text(p.text)
                    # 清除段落格式中的编号、缩进、对齐、间距等元素
                    pPr = p._element.get_or_add_pPr()
                    for tag in ["w:numPr", "w:ind", "w:jc", "w:spacing"]:
                        el = pPr.find(qn(tag))
                        if el is not None:
                            pPr.remove(el)
                    p.text = clean_text
                    # 强制设置标题样式
                    p.style = f'Heading {level}'
            counts['TITLE'] += 1
        elif p_type == 'BODY':
            apply_style(p, body_params, False)
            counts['BODY'] += 1
        elif p_type == 'LIST':
            target = list_params if list_params else body_params
            apply_style(p, target, True)
            counts['LIST'] += 1
    return counts

def generate_heading_structure(doc, heading_structure, heading_params):
    if not heading_structure:
        return 0
    count = 0
    if heading_params:
        XmlStyleEngine.build_and_bind(doc, heading_params)
    for item in heading_structure:
        level = item.get("level", 1)
        title = item.get("title", "标题")
        p = doc.add_paragraph()
        p.style = f'Heading {level}'
        p.text = title
        count += 1
    return count

def process_tables(doc, params):
    if not params: return 0
    count = 0
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    # 【核心修复】：将 force_indent_zero 改为 False！
                    # 只有这样才能做到“未提及的格式绝对不修改”，保留原本的对齐和缩进
                    apply_style(p, params, protect_indent=False, force_indent_zero=False) 
                    count += 1
    return count

def process_headers_footers(doc, header_params, footer_params):
    count = 0

    def update_hf_obj(hf_obj, params):
        if not params: return
        
        # 1. 准备工作：获取目标段落并吸取旧样式
        current_style = {}
        target_p = None
        
        if hf_obj.paragraphs:
            target_p = hf_obj.paragraphs[0]
            # [关键修复] 深度吸取样式，特别是中文字体
            current_style = extract_run_style(target_p)
            
            # 如果吸管没吸到字体名（常见于复杂样式），尝试回溯 Paragraph 样式
            if not current_style.get('font_name'):
                 # 简易回溯，防止样式完全丢失
                 try: 
                     current_style['font_name'] = target_p.style.font.name 
                 except: pass
        else:
            target_p = hf_obj.add_paragraph()

        # 2. 清理旧内容（但保留刚刚获取的 current_style）
        # 暴力清除所有子节点，防止新旧文本重叠
        if hf_obj._element is not None:
             # 保留 sectPr 等属性，只清空内容
             for child in list(hf_obj._element):
                 if child.tag.endswith('p') or child.tag.endswith('tbl'):
                     hf_obj._element.remove(child)
        
        # 3. 重建段落
        p = hf_obj.add_paragraph()
        
        # 4. 参数合并策略：用户输入 > 旧样式 > 默认值
        # 只有当用户显式指定了某项属性（不为None）时，才覆盖旧样式
        final_params = current_style.copy()
        
        for k, v in params.items():
            if v is not None:
                final_params[k] = v
        
        # 确保 text 存在
        if not final_params.get('text') and current_style.get('text'):
            final_params['text'] = current_style.get('text')
            
        # 5. 应用最终样式
        # 这里的 protect_indent=True 很重要，防止破坏页眉原本的布局
        apply_style(p, final_params, protect_indent=True)

    for section in doc.sections:
        # [修复] 必须先取消“首页不同”等特殊设置，否则修改可能看不见
        section.different_first_page_header_footer = False
        section.even_and_odd_headers = False
        
        if header_params: update_hf_obj(section.header, header_params)
        if footer_params: update_hf_obj(section.footer, footer_params)
        count += 1
    return count

def remove_empty_lines(doc):
    count = 0
    for i in range(len(doc.paragraphs) - 1, -1, -1):
        p = doc.paragraphs[i]
        if not p.text.strip():
            xml = p._element.xml
            if 'w:drawing' not in xml and 'w:pict' not in xml and 'w:br' not in xml:
                p._element.getparent().remove(p._element)
                count += 1
    return count

def set_page_margins(doc, margin_params):
    if not margin_params: return 0
    count = 0
    top, bottom = margin_params.get('top'), margin_params.get('bottom')
    left, right = margin_params.get('left'), margin_params.get('right')
    for section in doc.sections:
        if top is not None: section.top_margin = Cm(top)
        if bottom is not None: section.bottom_margin = Cm(bottom)
        if left is not None: section.left_margin = Cm(left)
        if right is not None: section.right_margin = Cm(right)
        count += 1
    return count

def create_element(name): return OxmlElement(name)
def create_attribute(element, name, value): element.set(qn(name), value)
def add_field(run, field_code):
    fldChar1 = create_element('w:fldChar'); create_attribute(fldChar1, 'w:fldCharType', 'begin')
    instrText = create_element('w:instrText'); create_attribute(instrText, 'xml:space', 'preserve'); instrText.text = field_code
    fldChar2 = create_element('w:fldChar'); create_attribute(fldChar2, 'w:fldCharType', 'separate')
    fldChar3 = create_element('w:fldChar'); create_attribute(fldChar3, 'w:fldCharType', 'end')
    run._element.append(fldChar1); run._element.append(instrText); run._element.append(fldChar2); run._element.append(fldChar3)


#  页码功能 (使用 XML 查找，防止 AttributeError)
# ==============================================================================
def set_page_numbers_only(doc, params):
    # 1. 参数清洗与默认值逻辑
    if not params: return
    
    fmt = params.get('format')
    align_str = params.get('alignment')
    align_map = {
        'LEFT': WD_ALIGN_PARAGRAPH.LEFT, 
        'CENTER': WD_ALIGN_PARAGRAPH.CENTER, 
        'RIGHT': WD_ALIGN_PARAGRAPH.RIGHT
    }
    alignment = align_map.get((align_str or 'CENTER').upper(), WD_ALIGN_PARAGRAPH.CENTER)
    
    # 2. 遍历所有节（Section）
    for section in doc.sections:
        # 强制统一页眉页脚设置，关闭“首页不同”等干扰项
        section.different_first_page_header_footer = False
        section.even_and_odd_headers = False
        footer = section.footer
        
        # --- 【核心修复：物理清空页脚所有内容】 ---
        # 无论用户是改格式还是改对齐，先将页脚内的段落和表格全部从 XML 树中移除
        for paragraph in footer.paragraphs:
            p_element = paragraph._element
            p_element.getparent().remove(p_element)
        for table in footer.tables:
            t_element = table._element
            t_element.getparent().remove(t_element)
            
        # 3. 设置页码的数字编码格式 (w:pgNumType)
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn('w:pgNumType'))
        if pgNumType is None:
            pgNumType = OxmlElement('w:pgNumType')
            sectPr.append(pgNumType)
        
        # 根据格式设定底层编码
        if fmt == 'chinese':
            pgNumType.set(qn('w:fmt'), 'chineseCounting')
        else:
            pgNumType.set(qn('w:fmt'), 'decimal')
        
        # 4. 创建纯净的新页脚段落
        p = footer.add_paragraph()
        nuke_paragraph_indent(p) # 调用您已有的清除缩进函数
        p.alignment = alignment
        
        # 强制写入对齐 XML 节点
        pPr = p._element.get_or_add_pPr()
        jc = pPr.get_or_add_jc()
        align_str_lower = {
            WD_ALIGN_PARAGRAPH.LEFT: 'left', 
            WD_ALIGN_PARAGRAPH.CENTER: 'center', 
            WD_ALIGN_PARAGRAPH.RIGHT: 'right'
        }.get(alignment, 'center')
        jc.set(qn('w:val'), align_str_lower)
        
        # 字体样式辅助函数
        def style_run(r, is_field=False):
            r.font.name = "Times New Roman"
            r.font.size = Pt(10.5)
            rPr = r._element.get_or_add_rPr()
            rFonts = rPr.get_or_add_rFonts()
            rFonts.set(qn('w:eastAsia'), "宋体")
            if is_field:
                rPr.set(qn('w:noProof'), '1')
        
        # 5. 根据用户指定的格式应用代码
        current_fmt = fmt if fmt else 'simple'
        
        if current_fmt == 'dash':
            r1 = p.add_run("- ")
            style_run(r1)
            r2 = p.add_run(); add_field(r2, "PAGE"); style_run(r2, True)
            r3 = p.add_run(" -")
            style_run(r3)
            
        elif current_fmt == 'page_x_of_y':
            r1 = p.add_run("第 ")
            style_run(r1)
            r2 = p.add_run(); add_field(r2, "PAGE"); style_run(r2, True)
            r3 = p.add_run(" 页 共 ")
            style_run(r3)
            r4 = p.add_run(); add_field(r4, "NUMPAGES"); style_run(r4, True)
            r5 = p.add_run(" 页")
            style_run(r5)
            
        elif current_fmt == 'chinese':
            r = p.add_run()
            add_field(r, r"PAGE \* CHINESENUM1")
            style_run(r, True)

        elif current_fmt == 'slash':
            r1 = p.add_run()
            add_field(r1, "PAGE")
            style_run(r1, True)
            r2 = p.add_run("/")
            style_run(r2)
            r3 = p.add_run()
            add_field(r3, "NUMPAGES")
            style_run(r3, True)

        elif current_fmt == 'dash_surround':
            r1 = p.add_run("-")
            style_run(r1)
            r2 = p.add_run()
            add_field(r2, "PAGE")
            style_run(r2, True)
            r3 = p.add_run("-")
            style_run(r3)

        else: # simple 格式
            r = p.add_run()
            add_field(r, "PAGE")
            style_run(r, True)

def add_toc(doc):
    p = doc.paragraphs[0].insert_paragraph_before()
    run = p.add_run()
    fldChar1 = OxmlElement('w:fldChar'); fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText'); instrText.set(qn('xml:space'), 'preserve'); instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    fldChar2 = OxmlElement('w:fldChar'); fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar'); fldChar3.set(qn('w:fldCharType'), 'end')
    run._element.append(fldChar1); run._element.append(instrText); run._element.append(fldChar2); run._element.append(fldChar3)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return True

def generate_template_from_config(config):
    """
    根据配置生成模板文档
    参数: config - 模板配置字典
    返回: io.BytesIO缓冲区
    """
    # 1. 创建空白文档
    doc = Document()

    # 2. 设置页面边距
    page_setup = config.get("page_setup", {})
    margins = page_setup.get("margins_cm", {})
    if margins:
        set_page_margins(doc, margins)

    # 3. 添加示例标题结构
    heading_params = config.get("heading_params", {})
    # 构建标题样式
    if heading_params:
        XmlStyleEngine.build_and_bind(doc, heading_params)
    for level in range(1, 5):
        level_key = f"heading_{level}_params"
        if level_key in heading_params:
            params = heading_params[level_key].copy()  # 避免修改原始配置
            # 设置标题文本
            params['text'] = f"示例{level}级标题"
            # 创建段落并应用样式
            p = doc.add_paragraph()
            p.style = doc.styles[f"Heading {level}"]
            apply_style(p, params, protect_indent=True)

    # 4. 添加示例正文
    body_params = config.get("body_params", {})
    if body_params:
        # 创建副本并设置文本
        params = body_params.copy()
        params['text'] = "这是一段示例正文文本，展示了正文的字体、字号、行距等样式设置。您可以根据需要修改此文本。"
        p = doc.add_paragraph()
        apply_style(p, params, protect_indent=False)

    # 5. 添加示例表格
    table_params = config.get("table_params", {})
    if table_params:
        # 添加表格标题
        p = doc.add_paragraph()
        p.add_run("示例表格：")

        # 创建3x3表格
        table = doc.add_table(rows=3, cols=3)
        # 【修改1】改用 "Table Grid"（网格型），这是 Word 中标准的无底纹、单细线黑框样式
        table.style = "Table Grid"

        # 设置表头
        header_cells = table.rows[0].cells
        header_cells[0].text = "列1"
        header_cells[1].text = "列2"
        header_cells[2].text = "列3"

        # 填充数据
        for i in range(1, 3):
            row_cells = table.rows[i].cells
            row_cells[0].text = f"数据{i}.1"
            row_cells[1].text = f"数据{i}.2"
            row_cells[2].text = f"数据{i}.3"

        # 应用表格样式
        font_name = table_params.get("font_name")
        font_size_pt = table_params.get("font_size_pt")
        is_bold_global = table_params.get("is_bold", False) # 用户是否勾选了整个表格加粗
        
        for row_idx, row in enumerate(table.rows):
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    # 默认文字居中，并强制清除表格内段落的段前段后间距，让表格更紧凑
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pPr = paragraph._element.get_or_add_pPr()
                    spacing = pPr.find(qn('w:spacing'))
                    if spacing is None:
                        spacing = OxmlElement('w:spacing')
                        pPr.append(spacing)
                    spacing.set(qn('w:before'), "0")
                    spacing.set(qn('w:after'), "0")
                    
                    for run in paragraph.runs:
                        if font_name:
                            run.font.name = font_name
                            rPr = run._element.get_or_add_rPr()
                            rFonts = rPr.get_or_add_rFonts()
                            rFonts.set(qn('w:eastAsia'), font_name)
                        if font_size_pt:
                            fs = font_size_pt
                            if isinstance(fs, str) and fs in XmlStyleEngine.CHINESE_PT_MAP:
                                fs = XmlStyleEngine.CHINESE_PT_MAP[fs]
                            try: run.font.size = Pt(float(fs))
                            except: pass
                        
                        # 【修改2】如果当前是第一行（row_idx == 0），强制加粗表头；或者用户全局勾选了加粗
                        if is_bold_global or row_idx == 0:
                            run.bold = True

    # 6. 设置页码（如果配置了）
    page_number = config.get("page_number", {})
    if page_number:
        set_page_numbers_only(doc, page_number)

    # 7. 保存到缓冲区
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    return buffer

# ================== 3. AI 交互层 ==================

def extract_params_from_ai(user_input, api_key):
    client = OpenAI(api_key=api_key, base_url=BASE_URL)
    system_prompt = """
    你是一个文档格式参数提取器。请根据用户的自然语言描述，提取出标准的 JSON 格式参数。

    【输出 JSON 结构】
    {
        "use_template": true/false,  
        "actions": { "remove_empty_lines": true/false, "add_toc": true/false },
        "page_setup": { "margins_cm": { "top": 2.54, "bottom": 2.54, "left": 3.17, "right": 3.17 } },
        "page_number": { "alignment": "CENTER", "format": "simple" },
        "structure_params": [ { "source_pattern": "digit_1_1", "target_level": 3 } ],
        "pattern_rules": [
            {
                "scope": { "parent_heading_text": "1.1 产品整体设计架构", "parent_level": 2 },
                "match": { "text_regex": "^\\d+\\.\\s+(.+)$" },
                "action": { "target_type": "heading", "target_level": 3, "use_multilevel_list": true, "keep_prefix": false }
            }
        ],
        "heading_structure": [
            {"level": 1, "title": "新的一级标题"},
            {"level": 2, "title": "新的二级标题"}
        ],
        "heading_params": {
            "heading_1_params": {
                "prefix_format": "第{C1}章", 
                "font_name": "黑体", "font_size_pt": "二号", "is_bold": false, "is_italic": false,
                "space_before_pt": 13, "space_after_pt": 13, "alignment": "CENTER", "line_spacing_pt": 29
            },
            "heading_2_params": {
                "prefix_format": "{A1}.{A2}", 
                "indent_chars": 0, "line_spacing": 1.5, "font_name": "微软雅黑", "font_size_pt": "小四", "is_bold": false, "is_italic": false
            }
        },
        "body_params": { "font_name": "...", "font_size_pt": 12, "color_rgb": [0,0,0], "alignment": "LEFT", "line_spacing": 1.5, "line_spacing_pt": 29, "indent_chars": 2, "hanging_chars": 2, "is_bold": false, "is_italic": false, "space_before_lines": 0, "space_after_lines": 0, "space_before_pt": 12, "space_after_pt": 12 }, 
        "table_params": { "font_name": "...", "font_size_pt": 10, "color_rgb": [0,0,0], "alignment": "CENTER", "line_spacing": 1.5, "line_spacing_pt": 29, "indent_chars": 2, "hanging_chars": 2, "space_before_lines": 0, "space_after_lines": 0, "space_before_pt": 12, "space_after_pt": 12, "is_bold": false, "is_italic": false },
        "image_params": { "alignment": "CENTER" }, 
        "header_params": { "text": "...", "alignment": "..." },
        "footer_params": { "text": "...", "alignment": "..." }
    }

    【页码格式映射】
    `page_number.format` 字段支持以下格式：
    | 用户描述 | 应转换为 |
    |---------|---------|
    | "1, 2, 3"、"简单页码" | "simple" |
    | "- 1 -"、"横线页码" | "dash" |
    | "第1页 共5页"、"第x页 共x页" | "page_x_of_y" |
    | "一、二、三"、"中文数字" | "chinese" |
    | "1/2/3"、"斜杠格式" | "slash" |
    | "-1-"、"前后横线" | "dash_surround" |

    【重要规则】
    **核心原则**：未提及即不修改！只返回用户明确提及需要修改的参数。对于任何样式字段（字体、字号、颜色、加粗、斜体、对齐、行距、缩进等），除非用户明确要求，否则不要输出该字段或必须设置为默认值。

    1. **增量修改**：只返回用户明确提及需要修改的参数。
    2. **绝不生成样例内容 (极其重要)**：
       - 当用户仅仅要求“设置多级标题”、“创建排版模板”、“配置格式”时，**绝对不要**输出 `heading_structure` 字段！
       - 只有当用户明确要求“帮我写个大纲”、“生成具体的标题文字内容”时，才允许输出 `heading_structure`。
    3. **多级标题精准设置与前缀生成 (heading_params)**：
       - 当要求"设置多级标题样式"时，必须强制输出至少前3级的配置。
       - `prefix_format` 映射：
         | 用户描述 | 应转换为 |
         |---------|---------|
         | 第一章、第1章 | "第{C1}章" |
         | "一、"格式、一级用大写一 | "{C1}、" |
         | "1.1"格式 | "{A1}.{A2}" |
         | "1.1.1"格式 | "{A1}.{A2}.{A3}" |
         | "1.1.1.1"格式 | "{A1}.{A2}.{A3}.{A4}" |
         | 无编号/不要编号 | "0" |
    4. **行距精准区分 (极重要)**：
       - 说“行距X磅”、“固定值X磅”，必须输出 `"line_spacing_pt": X`，**千万不要**输出 `line_spacing`。
       - 说”最小值X磅”，必须输出 `”line_spacing_pt”: X` 和 `”line_spacing_rule”: “atleast”`。
       - 说“X倍行距”（例如“单倍行距”、“1.5倍行距”、“2倍行距”、“多倍行距”），必须输出 `"line_spacing": X`（单倍=1，1.5倍=1.5，2倍=2，多倍根据具体倍数）。
    5. **常规字体控制（严禁脑补）**：
       - 除非明确要求“加粗”或“倾斜”，否则所有 `is_bold` 和 `is_italic` **必须输出 false**！绝对不要自行推测。
    6. **颜色控制 (严禁脑补)**：
       - 除非明确要求颜色，否则**不要**输出 `color_rgb`。
    7. **智能格式识别与标题转换 (structure_params/pattern_rules)**：
       - 当用户要求将特定格式的内容转换为标题时，必须明确区分“它长什么样(source_pattern)”和“它要变成几级(target_level)”。
       - 支持的 source_pattern 如下：
         - "digit_1" : 匹配 "1. 标题"、"1.标题"、"1 标题"、"1、标题"
         - "digit_1_1" : 匹配 "1.1 标题"、"1.2 标题"
         - "digit_1_1_1" : 匹配 "1.1.1 标题"
         - "digit_1_1_1_1" : 匹配 "1.1.1.1 标题"
         - "digit_1_1_1_1_1" : 匹配 "1.1.1.1.1 标题"
         - "digit_1_1_1_1_1_1" : 匹配 "1.1.1.1.1.1 标题"
         - "digit_1_1_1_1_1_1_1" : 匹配 "1.1.1.1.1.1.1 标题"
         - "digit_1_1_1_1_1_1_1_1" : 匹配 "1.1.1.1.1.1.1.1 标题"
         - "digit_1_1_1_1_1_1_1_1_1" : 匹配 "1.1.1.1.1.1.1.1.1 标题"
         - "chinese_1" : 匹配 "一、标题"
         - "chinese_chapter" : 匹配 "第一章 标题"、"第一部分 标题"
         - "brackets_cn" : 匹配 "（一）标题"、"(一) 标题"
         - "brackets_num" : 匹配 "（1）标题"、"(1) 标题"
       - 示例：用户说“把文档里 1.1 这种开头的全部设为三级标题”
         应输出：`"structure_params": [ { "source_pattern": "digit_1_1", "target_level": 3 } ]`
    8. **悬挂缩进、首行缩进与段前段后磅值**：
       - 如果要悬挂缩进2字符，请输出 `"hanging_chars": 2`。首行缩进输出 `"indent_chars": 2`。
       - 提到段前段后X磅，请输出 `"space_before_pt": X` 或 `"space_after_pt": X`。
    9. **段落精准修改 (paragraph_modifications)**：
       当用户要求修改特定段落时，使用 `paragraph_modifications` 字段：

       **定位方式**：
       - 按段落序号：用户说"修改第3段"、"把第5-10段改成..."
         输出：`"locate": { "by_index": { "start": 3 } }` 或 `{ "by_index": { "start": 5, "end": 11 } }`
         注意：start/end 使用 1-based 编号，end 是排他上界（如"第5-10段"对应 start=5, end=11）

       - 按关键词匹配：用户说"把包含'项目背景'的段落改成..."
         输出：`"locate": { "by_keyword": { "text": "项目背景", "match_type": "contains" } }`
         match_type 支持：contains（包含）、exact（精确匹配）、regex（正则表达式）

       - 按标题范围定位：用户说"修改'第一章'下面的第二段"或"修改第2章的内容"
         输出：`"locate": { "by_heading": { "parent_heading_text": "第一章" } }`
         可选字段：
         - parent_level: 标题级别（1-9），不指定时自动推断
         - relative_position: 标题下的第几个段落（1-based），不指定则修改该标题下的所有段落
         示例：
         - "修改第2章的内容" → `{ "by_heading": { "parent_heading_text": "第2章" } }`
         - "修改第一章下面的第二段" → `{ "by_heading": { "parent_heading_text": "第一章", "relative_position": 2 } }`
         - "修改1.1节下的第3段" → `{ "by_heading": { "parent_heading_text": "1.1", "relative_position": 3 } }`
         注意：不要输出 null 值，不指定的字段直接不输出

       **修改操作**：
       - 替换文本：`"text_action": { "type": "replace", "content": "新内容" }`
       - 追加文本：`"text_action": { "type": "append", "content": "追加内容" }`
       - 前置文本：`"text_action": { "type": "prepend", "content": "前置内容" }`
       - 删除文本：`"text_action": { "type": "delete" }`
       - 局部替换：`"text_action": { "partial_replace": { "find": "旧词", "replace_with": "新词" } }`
       - 样式修改：`"style": { "font_name": "宋体", "font_size_pt": 12, "is_bold": true }`
       - 格式修改：`"format": { "alignment": "CENTER", "line_spacing": 1.5, "indent_chars": 2 }`

       **示例输出**：
       示例1 - 按段落序号修改：
       {
           "paragraph_modifications": [
               {
                   "locate": { "by_index": { "start": 3 } },
                   "modify": {
                       "text_action": { "partial_replace": { "find": "2023年", "replace_with": "2024年" } },
                       "style": { "is_bold": true }
                   }
               }
           ]
       }

       示例2 - 按标题范围修改（修改第2章的所有内容）：
       {
           "paragraph_modifications": [
               {
                   "locate": { "by_heading": { "parent_heading_text": "第2章" } },
                   "modify": {
                       "style": { "font_name": "宋体", "font_size_pt": "小四", "is_bold": true, "color_rgb": [255, 0, 0] },
                       "format": { "line_spacing": 2.0 }
                   }
               }
           ]
       }

       示例3 - 按关键词匹配修改：
       {
           "paragraph_modifications": [
               {
                   "locate": { "by_keyword": { "text": "项目背景", "match_type": "contains" } },
                   "modify": { "style": { "is_bold": true } }
               }
           ]
       }
    """
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_input},
            ],
            temperature=0.0,
            response_format={"type": "json_object"},
        )
        data = json.loads(response.choices[0].message.content)

        # ================= 终极防御护盾：Python层拦截大模型幻觉 =================
        wants_italic = "斜" in user_input or "italic" in user_input.lower()
        wants_bold = "粗" in user_input or "bold" in user_input.lower()
        wants_color = "色" in user_input or "红" in user_input or "蓝" in user_input or "黑" in user_input
        
        # 加入全套中文老式字号白名单
        chinese_sizes = ["初号", "小初", "一号", "小一", "二号", "小二", "三号", "小三", "四号", "小四", "五号", "小五", "六号", "小六", "七号", "八号"]
        wants_font_size = any(word in user_input for word in ["字号", "大小", "pt", "磅", "字"] + chinese_sizes)
        
        # 扩充对齐与行距的宽容度白名单，加入段前段后
        wants_font_name = any(word in user_input for word in ["字体", "宋体", "黑体", "微软雅黑", "楷体", "仿宋", "新魏"])
        wants_alignment = any(word in user_input for word in ["对齐", "居中", "靠左", "靠右", "左侧", "右侧"])
        wants_line_spacing = any(word in user_input for word in ["行距", "行高", "倍", "最小值", "固定值", "间距", "段前", "段后", "磅", "pt", "点"])
        
        # 扩充缩进白名单，加入悬挂
        wants_indent = any(word in user_input for word in ["缩进", "首行", "悬挂"])
        
        # 页码防幻觉护盾，未提“页码”绝对不给修改
        wants_page_number = any(word in user_input for word in ["页码", "页数", "页脚"])

        def scrub_font(p):
            if not wants_italic and "is_italic" in p: del p["is_italic"]
            if not wants_bold and "is_bold" in p: del p["is_bold"]
            if not wants_color and "color_rgb" in p: del p["color_rgb"]
            if not wants_font_size and "font_size_pt" in p: del p["font_size_pt"]
            if not wants_font_name and "font_name" in p: del p["font_name"]
            if not wants_alignment and "alignment" in p: del p["alignment"]
            if not wants_line_spacing and "line_spacing" in p: del p["line_spacing"]
            if not wants_line_spacing and "line_spacing_pt" in p: del p["line_spacing_pt"]
            if not wants_line_spacing and "line_spacing_rule" in p: del p["line_spacing_rule"]
            if not wants_line_spacing and "space_before_pt" in p: del p["space_before_pt"]
            if not wants_line_spacing and "space_after_pt" in p: del p["space_after_pt"]
            if not wants_indent and "indent_chars" in p: del p["indent_chars"]
            if not wants_indent and "hanging_chars" in p: del p["hanging_chars"]
            if not wants_line_spacing:
        # 如果用户没提到间距相关词，则清除所有相关参数
                spacing_keys = [
                    "line_spacing", "line_spacing_pt", "line_spacing_rule", 
                    "space_before_pt", "space_after_pt", 
                    "space_before_lines", "space_after_lines"
                ]
                for skey in spacing_keys:
                    if skey in p: del p[skey]

        if data.get("heading_params"):
            for k, v in data["heading_params"].items():
                if isinstance(v, dict): scrub_font(v)
        if data.get("body_params"): scrub_font(data["body_params"])
        if data.get("table_params"): scrub_font(data["table_params"])

        # 段落精准修改的幻觉防御
        if data.get("paragraph_modifications"):
            for mod in data["paragraph_modifications"]:
                modify = mod.get("modify", {})
                style = modify.get("style")
                format_params = modify.get("format")
                if style and isinstance(style, dict):
                    scrub_font(style)
                if format_params and isinstance(format_params, dict):
                    scrub_font(format_params)

        # 如果用户没提到页码，一刀切掉 AI 顺手生成的 page_number 参数
        if not wants_page_number and "page_number" in data:
            del data["page_number"]
            
        return data
    except:
        return None

def validate_doc_state(doc_buffer):
    """轻量级文档状态验证，确保缓冲区有效"""
    if doc_buffer is None:
        raise ValueError("文档缓冲区为空")
    try:
        # 尝试读取文档，验证格式
        doc_buffer.seek(0)
        Document(doc_buffer)
        doc_buffer.seek(0)
        return True
    except Exception as e:
        raise ValueError(f"文档格式无效: {str(e)}")

def merge_parameters(user_params, template_config):
    final_params = {
        "structure_params": user_params.get("structure_params"),
        "pattern_rules": user_params.get("pattern_rules"),
        "actions": user_params.get("actions"),
        "page_setup": None,
        "page_number": user_params.get("page_number"),
        "body_params": {}, "table_params": {}, "heading_params": {}, "heading_structure": None, 
        "image_params": None, "header_params": None, "footer_params": None
    }
    use_template = user_params.get("use_template", False)
    
    if use_template and template_config:
        final_params["body_params"] = template_config.get("body_params", {}).copy()
        final_params["table_params"] = template_config.get("table_params", {}).copy()
        final_params["heading_params"] = template_config.get("heading_params", {}).copy()
        final_params["image_params"] = template_config.get("image_params")
        final_params["header_params"] = template_config.get("header_params")
        final_params["footer_params"] = template_config.get("footer_params")
        if template_config.get("page_setup"): 
            final_params["page_setup"] = template_config.get("page_setup").copy()
    
    def deep_update_dict(target_key):
        u_p = user_params.get(target_key)
        t_p = final_params.get(target_key)
        if u_p and t_p:
            for k, v in u_p.items():
                if v is not None: t_p[k] = v
        elif u_p:
            final_params[target_key] = u_p

    deep_update_dict("body_params")
    deep_update_dict("table_params")
    deep_update_dict("header_params")
    deep_update_dict("footer_params")
    deep_update_dict("image_params")
    deep_update_dict("heading_params")
    if user_params.get("heading_structure"): final_params["heading_structure"] = user_params.get("heading_structure")

    if user_params.get("page_setup"):
        if final_params["page_setup"] is None: final_params["page_setup"] = {}
        u_margins = user_params["page_setup"].get("margins_cm", {})
        if "margins_cm" not in final_params["page_setup"]: 
            final_params["page_setup"]["margins_cm"] = {}
        for k, v in u_margins.items():
            if v is not None: final_params["page_setup"]["margins_cm"][k] = v
            
    return final_params

# ================== Session & UI ==================
if "messages" not in st.session_state: st.session_state.messages = []
if "current_doc_buffer" not in st.session_state: st.session_state.current_doc_buffer = None
if "file_name" not in st.session_state: st.session_state.file_name = None
if "uploader_key" not in st.session_state: st.session_state.uploader_key = 0
if "template_config" not in st.session_state: 
    st.session_state.template_config = None
if "template_heading_count" not in st.session_state: st.session_state.template_heading_count = 3

def reset_session():
    st.session_state.messages = []
    st.session_state.current_doc_buffer = None
    st.session_state.file_name = None
    st.session_state.is_new_template = False
    st.session_state.uploader_key += 1
    st.rerun()

st.markdown("""
<div class="hero-banner">
    <div class="hero-content">
        <div class="hero-title">word 排版小助手 v1.0 </div>
        <div class="hero-subtitle">通信头部售前团队提供技术支持 | 致力于解决Word排版中的高频重复操作问题 </div>
    </div>
    <div class="mascot">🐟</div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.title("🎛️ 文档控制台")
    st.write(f"当前用户：**{st.session_state.current_user}**")
    if st.session_state.current_user in DEVELOPER_NAMES:
        st.divider()
        with st.expander("📊 数据统计后台 & 用户管理", expanded=False):
            # --- 1. 原有的刷新统计数据代码 ---
            if st.button("🔄 刷新统计数据"):
                try:
                    logs = []
                    with LOG_LOCK:
                        with open(LOG_FILE, "r", encoding="utf-8") as f:
                            for line in f.readlines():
                                if line.strip():
                                    try:
                                        logs.append(json.loads(line))
                                    except json.JSONDecodeError:
                                        continue
                    
                    user_counts = Counter([l['username'] for l in logs])
                    st.write("**使用频率统计：**")
                    st.table(dict(user_counts))
                    st.write("**最近 10 条记录：**")
                    for l in reversed(logs[-10:]):
                        st.caption(f"{l['timestamp']} | {l['username']}")
                        st.text(f"指令: {l['input'][:50]}...")
                        st.markdown("---")
                except FileNotFoundError:
                    st.info("暂无记录")

            st.divider()
            
            # --- 2. 新增：用户自助管理界面 ---
            st.subheader("👤 授权名单维护")
            
            # 添加新用户输入框
            c_input, c_btn = st.columns([2, 1])
            new_user = c_input.text_input("输入新同事姓名", placeholder="例如：张三", label_visibility="collapsed")
            if c_btn.button("➕ 确认授权", use_container_width=True):
                if new_user and new_user not in st.session_state.allowed_users_list:
                    st.session_state.allowed_users_list.append(new_user)
                    # 调用之前定义的保存函数，将新名单写入 allowed_users.json
                    save_allowed_users(st.session_state.allowed_users_list)
                    st.success(f"✅ 已成功授权：{new_user}")
                    time.sleep(1) # 给用户一点反馈时间
                    st.rerun()
                elif not new_user:
                    st.warning("请输入姓名")
                else:
                    st.info("该用户已在名单中")

            st.markdown("---")
            st.write("**当前已授权名单：**")
            
            # 展示名单并支持删除
            # 注意：此处使用 st.session_state.allowed_users_list 确保实时性
            for idx, user in enumerate(st.session_state.allowed_users_list):
                col_name, col_del = st.columns([3, 1])
                col_name.text(f"{idx+1}. {user}")
                # 为每个删除按钮设置唯一的 key 避免重复
                if col_del.button("🗑️ 移除", key=f"del_{user}_{idx}"):
                    st.session_state.allowed_users_list.remove(user)
                    save_allowed_users(st.session_state.allowed_users_list)
                    st.toast(f"已移除用户：{user}")
                    time.sleep(0.5)
                    st.rerun()
    st.info(
        "**💡 用户须知**\n\n"
        "1. **★重要说明**：请使用相对专业具体的词汇描述，如磅、行、行距、缩进等，避免使用模糊词汇如“适当”、“一些”等。\n"
        "2. **文档创建**：无需上传文档，可直接输入需求创建新文档。\n"
        "3. **标题识别**：将特定格式内容转换为指定层级标题。\n"
        "4. **涵盖功能**：多级标题、字体、表格、图片、页眉页脚页边距、页码格式等全方位设置。\n"
        "5. **多轮修改**：支持多轮修改，每次操作均在上一轮结果上叠加。\n"
        )

    with st.expander("📝 使用示例", expanded=False):
        st.markdown("**智能标题识别功能**")
        st.markdown("""
        适用场景：格式刷功能，快速将文本内容刷成指定的多级标题。

        **示例指令：**
        - "将1.1/1.2这样开头的内容设置为X级别标题"
        - "将第一章、第二章这样的内容设置为X级别标题"
        - "将（一）、（二）这样的内容设置为X级别标题"
        - "将1./2./3.格式的内容设置为X级别标题"
        - "暂不支持符号开头的内容识别”
        """)

        st.markdown("**文档创建功能**")
        st.markdown("""
        适用场景：解决在可研、论文场景下，复杂的多级标题设置要求
                    

        **示例指令：**
        - "创建一个文档，包含多级标题，要求如下："
        - "第一章一级标题(黑体，红色，三号字，首行无缩进，段前17磅，段后17磅，行距29磅)"
        - "1.1二级标题（宋体，橙色，粗体，三号字，首行缩进2字符，段前13磅，段后13磅，行距29磅）"
        - "1.1.1三级标题（宋体，黄色，粗体，四号字，首行缩进2字符，段前0磅，段后6磅，行距26磅）"

        """)

        st.markdown("**指定内容修改**")
        st.markdown("""
        适用场景：严格区分正文、表格、图片范围，满足不同内容的设置需求
        
        **示例指令：**           
        - "将正文段落修改为宋体、小四、加粗"
        - "将表格修改为微软雅黑、10磅、居中对齐"
        - "将图片调整为左对齐、右对齐、居中"
        """)

    st.divider()
    with st.expander("📂 工作台 (文档 & 模板)", expanded=True):
        target_file = st.file_uploader("👉🏻上传待修改的文档 (Target)", type=["docx"], key=f"target_{st.session_state.uploader_key}")

    # 模板创建器 
    st.divider()
    with st.expander("🛠️ 快速模板创建器", expanded=False):
        # --- 1. 定义通用选项字典与映射关系 ---
        FONTS = ["宋体", "黑体", "仿宋", "楷体", "微软雅黑", "华文宋体", "华文黑体", "华文仿宋", "华文楷体", "Arial", "Times New Roman"]
        SIZES = ["初号", "小初", "一号", "小一", "二号", "小二", "三号", "小三", "四号", "小四", "五号", "小五", "六号", "小六", "10", "12", "14", "16", "18"]
        ALIGN_MAP = {"左对齐": "LEFT", "居中": "CENTER", "右对齐": "RIGHT", "两端对齐": "JUSTIFY"}
        PN_FMT_MAP = {"简单数字 (1, 2, 3)": "simple", "横线页码 (- 1 -)": "dash", "第X页 共Y页": "page_x_of_y", "中文数字 (一, 二)": "chinese", "斜杠格式 (1/2)": "slash", "前后横线 (-1-)": "dash_surround"}
        
        WORD_COLORS = {"自动 (黑)": "#000000", "暗红": "#C00000", "红色": "#FF0000", "橙色": "#FFC000", "黄色": "#FFFF00", "浅绿": "#92D050", "绿色": "#00B050", "浅蓝": "#00B0F0", "蓝色": "#0070C0", "深蓝": "#002060", "紫色": "#7030A0", "灰色": "#808080"}

        def hex_to_rgb(hex_color): return [int(hex_color.lstrip('#')[i:i+2], 16) for i in (0, 2, 4)]

        # --- 2. 界面构建 (舒适双列布局) ---
        template_name = st.text_input("模板名称", value="我的标准模板", label_visibility="collapsed")

        # 缩短 Tab 名称防止折行
        tab1, tab2, tab3, tab4 = st.tabs(["页面", "标题", "正文", "其他"])

        with tab1:
            enable_page_setup = st.checkbox("⚙️ 启用页面与页码", value=True)
            if enable_page_setup:
                st.markdown("##### 边距 (cm)")
                c1, c2 = st.columns(2)
                top = c1.number_input("上边距", value=2.54, step=0.1)
                bottom = c2.number_input("下边距", value=2.54, step=0.1)
                left = c1.number_input("左边距", value=3.17, step=0.1)
                right = c2.number_input("右边距", value=3.17, step=0.1)

                st.markdown("##### 页码")
                c3, c4 = st.columns(2)
                pn_align_ui = c3.selectbox("位置", ["左对齐", "居中", "右对齐"], index=1)
                pn_fmt_ui = c4.selectbox("样式", list(PN_FMT_MAP.keys()), index=0)

        with tab2:
            enable_heading_setup = st.checkbox("⚙️ 启用标题样式", value=True)
            heading_fonts, heading_sizes, heading_prefixes, heading_bold, heading_italic, heading_colors = {}, {}, {}, {}, {}, {}
            
            if enable_heading_setup:
                default_h_fonts = ["黑体", "微软雅黑", "微软雅黑", "微软雅黑"] + ["宋体"] * 5
                default_h_sizes = ["二号", "三号", "小三", "四号"] + ["小四"] * 5
                
                default_h_prefixes = [
                    "第{C1}章", 
                    "{A1}.{A2}", 
                    "{A1}.{A2}.{A3}", 
                    "{A1}.{A2}.{A3}.{A4}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}.{A8}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}.{A8}.{A9}"
                ]
                
                prefix_opts = [
                    "第{C1}章", "{C1}、", "{A1}.", 
                    "{A1}.{A2}", 
                    "{A1}.{A2}.{A3}", 
                    "{A1}.{A2}.{A3}.{A4}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}.{A8}", 
                    "{A1}.{A2}.{A3}.{A4}.{A5}.{A6}.{A7}.{A8}.{A9}", 
                    "0 (无编号)"
                ]

                # 采用 Expander 折叠面板，保持界面整洁
                for level in range(1, st.session_state.template_heading_count + 1):
                    # 下方的 for 循环代码保持不变...
                    with st.expander(f"🔖 第 {level} 级标题", expanded=(level==1)):
                        c1, c2 = st.columns(2)
                        heading_fonts[level] = c1.selectbox("字体", FONTS, index=FONTS.index(default_h_fonts[level-1]) if default_h_fonts[level-1] in FONTS else 0, key=f"h{level}_font")
                        heading_sizes[level] = c2.selectbox("字号", SIZES, index=SIZES.index(default_h_sizes[level-1]) if default_h_sizes[level-1] in SIZES else 0, key=f"h{level}_size")
                        
                        c3, c4 = st.columns(2)
                        init_idx = prefix_opts.index(default_h_prefixes[level-1]) if default_h_prefixes[level-1] in prefix_opts else 0
                        heading_prefixes[level] = c3.selectbox("编号", prefix_opts, index=init_idx, key=f"h{level}_prefix")
                        
                        color_opt = c4.selectbox("颜色", list(WORD_COLORS.keys()) + ["自定义..."], index=0, key=f"h{level}_color_opt")
                        if color_opt == "自定义...": heading_colors[level] = c4.color_picker("拾色", "#000000", key=f"h{level}_cp", label_visibility="collapsed")
                        else: heading_colors[level] = WORD_COLORS[color_opt]

                        c5, c6 = st.columns(2)
                        heading_bold[level] = c5.checkbox("加粗", value=True if level <= 2 else False, key=f"h{level}_bold")
                        heading_italic[level] = c6.checkbox("倾斜", value=False, key=f"h{level}_italic")
                
                # 层级控制按钮
                b1, b2 = st.columns(2)
                if b1.button("➕ 增加一层", use_container_width=True) and st.session_state.template_heading_count < 9:
                    st.session_state.template_heading_count += 1; st.rerun()
                if b2.button("➖ 减少一层", use_container_width=True) and st.session_state.template_heading_count > 1:
                    st.session_state.template_heading_count -= 1; st.rerun()

        with tab3:
            enable_body_setup = st.checkbox("⚙️ 启用正文样式", value=True)
            if enable_body_setup:
                st.markdown("##### 基础排版")
                c1, c2 = st.columns(2)
                body_font = c1.selectbox("正文字体", FONTS, index=FONTS.index("宋体"))
                body_size = c2.selectbox("正文字号", SIZES, index=SIZES.index("小四"))
                
                c3, c4 = st.columns(2)
                body_align_ui = c3.selectbox("对齐方式", list(ALIGN_MAP.keys()), index=3)
                body_indent = c4.number_input("首行缩进(字符)", value=2.0, step=0.5, min_value=0.0)

                st.markdown("##### 间距与样式")
                c5, c6 = st.columns(2)
                ls_type = c5.selectbox("行距", ["单倍行距", "1.5倍行距", "2倍行距", "多倍行距", "固定值"])
                if ls_type == "多倍行距": ls_val = c6.number_input("倍数", value=1.25, step=0.1, min_value=0.5)
                elif ls_type == "固定值": ls_val = c6.number_input("磅值", value=20.0, step=1.0, min_value=5.0)
                else: ls_val = None; c6.write("")

                c7, c8 = st.columns(2)
                color_opt_body = c7.selectbox("字体颜色", list(WORD_COLORS.keys()) + ["自定义..."], index=0, key="body_color_opt")
                if color_opt_body == "自定义...": body_color = c7.color_picker("拾色", "#000000", key="body_cp", label_visibility="collapsed")
                else: body_color = WORD_COLORS[color_opt_body]
                
                bc1, bc2 = c8.columns(2)
                body_bold = bc1.checkbox("加粗", key="body_bold")
                body_italic = bc2.checkbox("倾斜", key="body_italic")

        with tab4:
            enable_adv_setup = st.checkbox("⚙️ 启用表格/图片设置", value=True)
            if enable_adv_setup:
                st.markdown("##### 表格样式")
                c1, c2 = st.columns(2)
                table_font = c1.selectbox("表格字体", FONTS, index=FONTS.index("宋体"), key="t_font")
                table_size = c2.selectbox("表格字号", SIZES, index=SIZES.index("五号"), key="t_size")
                
                c3, c4 = st.columns(2)
                table_align_ui = c3.selectbox("表格对齐", ["左对齐", "居中", "右对齐"], index=1, key="t_align")
                color_opt_table = c4.selectbox("表格文字颜色", list(WORD_COLORS.keys()) + ["自定义..."], index=0, key="t_color_opt")
                if color_opt_table == "自定义...": table_color = c4.color_picker("拾色", "#000000", key="t_cp", label_visibility="collapsed")
                else: table_color = WORD_COLORS[color_opt_table]

                tc1, tc2 = st.columns(2)
                table_bold = tc1.checkbox("加粗 ", key="table_bold")
                table_italic = tc2.checkbox("倾斜 ", key="table_italic")

                st.markdown("##### 图片样式")
                image_align_ui = st.selectbox("默认对齐方式", ["左对齐", "居中", "右对齐"], index=1, key="i_align")

        # --- 3. 生成动作 ---
        if st.button("🚀 生成并获取模板", type="primary", use_container_width=True):
            template_config = {"template_name": template_name}
            if enable_page_setup:
                template_config["page_setup"] = {"margins_cm": {"top": top, "bottom": bottom, "left": left, "right": right}}
                template_config["page_number"] = {"alignment": ALIGN_MAP.get(pn_align_ui, "CENTER"), "format": PN_FMT_MAP[pn_fmt_ui]}
            
            if enable_heading_setup:
                template_config["heading_params"] = {
                    f"heading_{level}_params": {
                        "font_name": heading_fonts[level], "font_size_pt": heading_sizes[level],
                        "prefix_format": "0" if "无编号" in heading_prefixes[level] else heading_prefixes[level],
                        "is_bold": heading_bold[level], "is_italic": heading_italic[level], "color_rgb": hex_to_rgb(heading_colors[level])
                    } for level in range(1, st.session_state.template_heading_count + 1)
                }

            if enable_body_setup:
                # 注入 "space_before_pt": 0 和 "space_after_pt": 0 强制清除默认的段后10磅
                body_params_dict = {
                    "font_name": body_font, 
                    "font_size_pt": body_size, 
                    "alignment": ALIGN_MAP[body_align_ui], 
                    "indent_chars": body_indent, 
                    "is_bold": body_bold, 
                    "is_italic": body_italic, 
                    "color_rgb": hex_to_rgb(body_color),
                    "space_before_pt": 0,
                    "space_after_pt": 0
                }
                if ls_type == "单倍行距": body_params_dict["line_spacing"] = 1.0
                elif ls_type == "1.5倍行距": body_params_dict["line_spacing"] = 1.5
                elif ls_type == "2倍行距": body_params_dict["line_spacing"] = 2.0
                elif ls_type == "多倍行距": body_params_dict["line_spacing"] = ls_val
                elif ls_type == "固定值": body_params_dict["line_spacing_pt"] = ls_val; body_params_dict["line_spacing_rule"] = "exact"
                template_config["body_params"] = body_params_dict

            if enable_adv_setup:
                template_config["table_params"] = {"font_name": table_font, "font_size_pt": table_size, "alignment": ALIGN_MAP.get(table_align_ui, "CENTER"), "is_bold": table_bold, "is_italic": table_italic, "color_rgb": hex_to_rgb(table_color)}
                template_config["image_params"] = {"alignment": ALIGN_MAP.get(image_align_ui, "CENTER")}

            try:
                template_buffer = generate_template_from_config(template_config)
                st.success(f"✅ 模板 '{template_name}' 已就绪！")
                 # ==== 新增：记录手动创建模板的操作 ====
                try:
                    save_audit_log(st.session_state.current_user, f"【面板操作】创建自定义模板: {template_name}", "生成成功")
                except: pass
                st.download_button(
                    label="📥 点击下载您的专属模板",
                    data=template_buffer.getvalue(),
                    file_name=f"{template_name}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key=f"template_download_{time.time_ns()}"
                )
            except Exception as e:
                st.error(f"❌ 模板创建失败: {str(e)}")

    if target_file and target_file.name != st.session_state.file_name:
        st.session_state.file_name = target_file.name
        st.session_state.current_doc_buffer = io.BytesIO(target_file.getvalue())
        st.session_state.messages = [{"role": "assistant", "content": f"🤖 滴~ 文档已锁定：**{target_file.name}**\n请下达修改指令。"}]
        st.rerun()

    if st.session_state.current_doc_buffer:
        st.markdown("<div style='margin-top: 2rem;'></div>", unsafe_allow_html=True)
        if st.button("🗑️ 开启新会话 (一键重置)", use_container_width=True): 
            reset_session()

for msg in st.session_state.messages:
    with st.chat_message(msg["role"], avatar="🐟" if msg["role"]=="assistant" else "👤"):
        st.markdown(msg["content"])
        if msg.get("download_data"):
            dl = msg["download_data"]
            st.download_button(label=dl["label"], data=dl["data"], file_name=dl["file_name"], key=dl["key"])

if prompt := st.chat_input("请告诉我，你想怎么修改这篇文档，或者创建什么模板..."):
    # 如果没有文档，自动创建新文档
    if not st.session_state.current_doc_buffer:
        # 创建空白文档
        new_doc = Document()
        new_buffer = io.BytesIO()
        new_doc.save(new_buffer)
        new_buffer.seek(0)
        st.session_state.current_doc_buffer = new_buffer
        st.session_state.file_name = "新建排版模板.docx"
        # 设置模板创建标志
        st.session_state.is_new_template = True
        # 提示用户已创建新文档
        st.session_state.messages.append({"role": "assistant", "content": "📄 **已为您创建空白模板文档**\n请描述您想要的格式要求，我将为您创建模板..."})

    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar="👤"): st.markdown(prompt)

    with st.chat_message("assistant", avatar="🐟"):
        with st.spinner("正在疯狂敲代码..."):
            ai_resp = extract_params_from_ai(prompt, API_KEY)
            
            if ai_resp:
                # 验证文档状态
                validate_doc_state(st.session_state.current_doc_buffer)
                current_bytes = st.session_state.current_doc_buffer.getvalue()
                work_buffer = io.BytesIO(current_bytes)
                doc = Document(work_buffer)
                
                # [核心修复] 上下文保持逻辑
                # 只要存在模板配置，我们就把它作为"默认值"，AI的参数作为"覆盖值"
                # 这样可以保证：修改页眉文字时，模板里定义的页眉颜色/字体不会丢失
                template_cfg = st.session_state.get("template_config")
                if template_cfg:
                    active_params = merge_parameters(ai_resp, template_cfg)
                else:
                    active_params = ai_resp

                # 报告与执行逻辑
                report = []
                actions = active_params.get('actions') or {}
                # ... (后续代码与之前保持完全一致，不需要改动) ...
                if actions.get('remove_empty_lines'):
                    removed = remove_empty_lines(doc)
                    if removed > 0: report.append(f"吸走空行 {removed} 行")
                if actions.get('add_toc'):
                    add_toc(doc)
                    report.append("目录已植入")
                
                if active_params.get('page_setup'):
                    set_page_margins(doc, active_params['page_setup'].get('margins_cm'))
                    report.append("页边距已重塑")
                
                if active_params.get('page_number'):
                    set_page_numbers_only(doc, active_params['page_number'])
                    report.append("页码已盖戳")

                # 先执行更精确的 pattern_rules，再执行通用的结构识别
                pr_count = process_pattern_rules(doc, active_params.get('pattern_rules'), active_params.get('heading_params'))
                if pr_count > 0:
                    report.append(f"模式识别标题 {pr_count} 个")

                s_count = process_smart_structure(doc, active_params.get('structure_params'), active_params.get('heading_params'))
                if s_count > 0:
                    report.append(f"智能识别标题 {s_count} 个")

                # 段落精准修改
                pm_count = process_paragraph_modifications(doc, active_params.get('paragraph_modifications'))
                if pm_count > 0:
                    report.append(f"精准修改段落 {pm_count} 处")

                c_counts = process_content_style(doc, active_params)
                if c_counts['BODY'] > 0 and active_params.get('body_params'): 
                    report.append(f"正文排版 {c_counts['BODY']} 段")
                if c_counts['IMG'] > 0 and active_params.get('image_params'): 
                    report.append(f"图片对齐 {c_counts['IMG']} 张")
                if c_counts['LIST'] > 0 and (active_params.get('list_params') or active_params.get('body_params')):
                    report.append(f"列表优化 {c_counts['LIST']} 处")
                if c_counts['TITLE'] > 0 and active_params.get('heading_params') and not s_count:
                    report.append(f"标题格式更新 {c_counts['TITLE']} 个")
                
                if active_params.get('table_params'):
                    t_count = process_tables(doc, active_params.get('table_params'))
                    if t_count > 0: report.append(f"美化表格 {t_count} 个")
                
                if active_params.get('header_params'):
                     process_headers_footers(doc, active_params.get('header_params'), None)
                     report.append("页眉已更新")
                if active_params.get('footer_params'):
                     process_headers_footers(doc, None, active_params.get('footer_params'))
                     report.append("页脚已更新")

                new_buffer = io.BytesIO()
                doc.save(new_buffer)
                new_buffer.seek(0)
                st.session_state.current_doc_buffer = new_buffer
                
                # 检查是否是模板创建场景
                if st.session_state.get('is_new_template'):
                    # 模板创建成功消息
                    if report:
                        detail_str = " | ".join(report)
                        reply = f"🎉 **模板创建成功！**\n已按照您的要求创建了格式模板，包含：\n- {detail_str}\n点击下方按钮下载模板文档。"
                    else:
                        reply = "🎉 **模板创建成功！**\n已按照您的要求创建了格式模板。\n点击下方按钮下载模板文档。"
                    # 清除模板创建标志
                    st.session_state.is_new_template = False
                else:
                    # 普通文档修改消息
                    if report:
                        detail_str = " | ".join(report)
                        reply = f"✨ **搞定，so easy！** {detail_str}"
                    else:
                        reply = "✨ **指令已接收** (但似乎文档里没有需要变更的地方)"
                        # ================= 新增：记录用户的 AI 排版操作 =================
                try:
                    # 提取本次排版到底改了什么，作为审计结果
                    audit_result = " | ".join(report) if report else "无有效样式变更/生成空白模板"
                    # 写入日志文件
                    save_audit_log(st.session_state.current_user, prompt, audit_result)
                except Exception as e:
                    pass # 防止日志写入失败影响用户正常下载文档
                
                btn_key = f"dl_{int(time.time())}"
                file_ver = f"modified_{st.session_state.file_name}"
                st.markdown(reply)
                st.download_button(label="📥 拿走不谢", data=new_buffer.getvalue(), file_name=file_ver, key=btn_key)
                st.session_state.messages.append({"role": "assistant", "content": reply, "download_data": {"label": "📥 拿走不谢", "data": new_buffer, "file_name": file_ver, "key": btn_key}})
            else: st.error("在下没听懂，换个说法试试？")