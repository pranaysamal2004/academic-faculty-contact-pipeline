"""
stage2_extract_contacts.py (v3 - Patched)
-----------------------------------------
STAGE 2 (Multi-Tier): Extracts clean Faculty, Postdoctoral Researchers, Research Scholars,
and PhD Students from Department_URL_Master.xlsx.

Fixes in v3:
  1. Fixes the "1-Email Skip Bug": always extracts and crawls professor profile links when
     a page returns < 3 direct emails (never stops after seeing 1 footer email).
  2. Fixes Professor-to-Postdoc/PhD Misclassification: strips past-bio & recruitment phrases
     (e.g., 博士后出站, 招收博士研究生, 博士生导师) and checks Faculty ranks FIRST on the
     profile header before checking Postdoc/PhD Student labels.
  3. Eliminates blank-name office mailboxes (drops rows with blank names + expanded office
     email regex & 4-char Chinese nav-label rejection).
  4. Consistent 8-column output across All_Contacts and all Department tabs.

Usage:
    python stage2_extract_contacts.py
"""

import re
import time
import urllib.parse
import urllib3
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from requests.adapters import HTTPAdapter
import pandas as pd
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ================= STAGE 2 CONFIG =================
MASTER_FILE = r""
OUTPUT_FILE = r""
COUNTRY_NAME = "China"

INCLUDE_MASTERS = False         # Set True if you also want Master's students
FOLLOW_LAB_LINKS = True         # Follow 1-hop Lab / Group links on professor profiles
MAX_LAB_HOPS_PER_URL = 8

MAX_WORKERS = 12
REQUEST_TIMEOUT = 10
MAX_LIST_PAGES_PER_URL = 8      # Raised from 6 -> 8 for larger schools
MAX_PROFILES_PER_URL = 160      # Raised from 120 -> 160 for larger schools

USE_BROWSER_FOR_WAF = True
BROWSER_HEADLESS = False        # False is required for Chinese RuiSu JS WAF challenges
WAF_MAX_WAIT_SEC = 10.0
MAX_LIST_PAGES_WAF = 4
MAX_PROFILES_WAF = 80
# ==================================================

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36"
}

BAD_EMAIL_EXACT_LOCALS = {
    "webmaster", "info", "admin", "office", "postmaster", "admission", "admissions",
    "international", "undergraduate", "graduate", "alumni", "giving", "hr", "recruit",
    "recruitment", "contact", "service", "support", "master", "phd", "talent", "talents",
    "bgs", "jwc", "xgb", "yjs", "zsb", "kyc", "rlzyb", "zzb", "dzb", "xxb", "xyb",
    "sec", "secretary", "dean", "president", "inspect", "copyright", "noreply", "no-reply",
    "wgsj", "iomse", "tyutcic", "jxgcxy", "wdy", "hkyh", "x2js", "szdw", "rsc", "cwc", "gjc",
    "dscpc", "glxy", "gjjyxy", "gjjlc", "sfc", "gdkeyan", "cust", "dxy", "clyuanzhang",
    "clyb", "jdgcxy", "jxxy", "zdh", "jqrxy", "xzxy", "sues", "xyw", "eea", "jxx",
    "nyhgx", "iam", "sspu_xz", "lgdzdh", "dzdqgcxy", "jsjyzyx", "jxyclxy", "ecutccbm",
    "clxysj", "clxyyz", "jsjyb", "xxgcxy", "jsj", "lzhbgs", "nvtubgs2024", "nvtuxzxx",
    "jtdbaoweichu", "nnzyjob", "shuji", "xiaozhang", "chem", "hcsjxx",
    "zdhxy", "jsjkxxy", "gdxy", "skdclxy", "skdjddz", "sxytjxy", "jsjxy",
    "gxustlxy", "gxust", "tykjdxclxy", "dqxyjw", "kyczhk", "jysf", "xjnzd", "xjnzdjw"
}

BAD_EMAIL_LOCAL_REGEX = re.compile(
    r"(?:bgs\d*|xzxx|baowei|yuanzhang|xysj|xyyz|yzyx|gcxy|job\d*|dzb|rlzyb)$",
    re.IGNORECASE,
)

BAD_EMAIL_SUBSTRINGS = (
    "webmaster@", "postmaster@", "noreply@", "no-reply@", "copyright@",
    "admission", "office@"
)

JUNK_NAMES = {
    "email", "e-mail", "mail", "tel", "phone", "office", "address", "more",
    "details", "detail", "profile", "homepage", "website", "cv", "bio", "copyright",
    "professor", "associate professor", "assistant professor", "faculty",
    "staff", "people", "home", "contact", "contact us", "research", "student",
    "students", "phd", "phd student", "postdoc", "postdoctoral", "researcher",
    "research scholar", "fellow", "team", "members", "lab", "group", "overview",
    "list", "index", "next", "prev", "the", "back", "english", "chinese", "中文",
    "首页", "上一页", "下一页", "尾页", "更多", "详情", "师资队伍", "教师名录",
    "邮箱", "电话", "教授", "副教授", "讲师", "博士后", "研究员", "博士生", "硕士生",
    "常用链接", "书记信箱", "院长信箱", "中华人民共和国教育部", "治理结构", "共产党员网",
    "电子信息工程系", "学子风采", "主页", "易班", "研究生", "中级职称",
    "委员会", "图书馆", "校历", "关工委", "教务处", "教务部", "学信网",
    "校史馆", "大家谈", "下页", "详细", "特聘", "校聘", "教职工", "中职",
    "硕士点", "书记", "数学系", "化学系", "捐赠", "vpn", "college profile"
}

CN_COMPOUND_SURNAMES = (
    "欧阳", "司马", "诸葛", "上官", "慕容", "皇甫", "夏侯",
    "东方", "公孙", "令狐", "尉迟", "长孙", "端木", "轩辕"
)

CN_NAV_JUNK = (
    "学院", "大学", "中心", "主页", "通知", "新闻", "概况", "简介", "介绍", "机构",
    "领导", "历史", "沿革", "指南", "设置", "成员", "动态", "联系", "名录", "团队",
    "培养", "招生", "科研", "教学", "党建", "学生", "工作", "合作", "交流", "本科",
    "学术", "实验", "办公", "下载", "管理", "服务", "人才", "师资", "荣誉", "平台",
    "学科", "专业", "课程", "就业", "校友", "国际", "工会", "制度", "公告", "招聘",
    "校园", "风光", "风景", "地图", "首页", "网站", "学校", "标识", "校标", "访客",
    "入口", "职能", "部门", "智慧", "网络", "理政", "常用", "链接", "信箱", "教育部",
    "治理", "结构", "党员", "风采", "工程系", "班车", "车队", "通道", "职称",
    "委员会", "图书馆", "校历", "关工委", "教务", "学信网", "校史馆", "硕士点",
    "教职工", "数学系", "化学系", "物理系", "查看更多", "高职高专", "教育厅", "数学会"
)

# Noise stripped BEFORE designation matching (fixes false Deans AND Professors downgraded to Postdoc/PhD!)
DESIGNATION_NOISE_PATTERNS = [
    r"院长信箱", r"书记信箱", r"院长奖学金", r"院长特别奖", r"院长优秀奖",
    r"院长办公", r"院长寄语", r"院长致辞", r"副校长", r"校长信箱",
    r"dean['’]?s?\s*(?:mailbox|office|list|award|scholarship|message|welcome)",
    # Recruitment / supervision / past-degree phrases that appear on Professors' CVs
    r"招收[\u4e00-\u9fff]{0,6}(?:博士后|博士研究生|博士生|硕士研究生|硕士生)",
    r"指导[\u4e00-\u9fff]{0,6}(?:博士后|博士研究生|博士生|硕士研究生|硕士生)",
    r"培养[\u4e00-\u9fff]{0,6}(?:博士后|博士研究生|博士生|硕士研究生|硕士生)",
    r"博士后合作导师", r"博士生导师", r"硕士生导师", r"博士研究生导师", r"硕士研究生导师",
    r"(?:曾|历任|先后|毕业于|完成|从事|进入)[\u4e00-\u9fff]{0,12}博士后(?:研究|工作|流动站|出站)?",
    r"博士后(?:出站|流动站|经历|工作经历|研究工作)",
    r"(?:获|取得|攻读|毕业于)[\u4e00-\u9fff]{0,8}博士(?:学位|研究生)?",
    r"\b(?:received|earned|obtained|completed)\s+(?:his|her|a)?\s*(?:ph\.?d\.?|doctoral|postdoc\w*)\b",
    r"\bph\.?d\.?\s*(?:supervisor|advisor|mentor|degree|in\s+[a-z]+|from\s+[a-z]+)\b",
    r"\bpostdoc(?:toral)?\s+(?:training|experience|work)\b",
]

# FIXED ORDER: Core Faculty & Research Fellow ranks FIRST -> then Research Scholar -> then Postdoc / PhD Student!
DESIGNATION_RULES = [
    # 1. Core Faculty ranks (checked FIRST so professors are never downgraded by past postdoc/PhD bio text)
    ("Associate Professor", "Faculty", [
        r"\bassociate\s+professor\b", r"\bassoc\.?\s*prof\.?\b", r"副教授"
    ]),
    ("Assistant Professor", "Faculty", [
        r"\bassistant\s+professor\b", r"\basst\.?\s*prof\.?\b", r"助理教授"
    ]),
    ("Professor", "Faculty", [
        r"\bprofessor\b", r"\bprof\.?\b", r"(?<!副)(?<!助理)教授"
    ]),
    ("Associate Research Fellow", "Research Scholar", [
        r"\bassociate\s+research\s*(?:fellow|professor)\b", r"副研究员"
    ]),
    ("Assistant Research Fellow", "Research Scholar", [
        r"\bassistant\s+research\s*(?:fellow|professor)\b", r"助理研究员"
    ]),
    ("Research Fellow", "Research Scholar", [
        r"\bresearch\s*(?:fellow|professor)\b", r"(?<!副)(?<!助理)研究员"
    ]),
    ("Senior Engineer", "Faculty", [
        r"\bsenior\s+engineer\b", r"正高级工程师", r"高级工程师"
    ]),
    ("Lecturer", "Faculty", [
        r"\blecturer\b", r"讲师"
    ]),
    # 2. Explicit administrative Dean titles ONLY
    ("Associate Dean", "Faculty", [
        r"(?:现任|担任|职务\s*[:：]\s*)副院长", r"\bassociate\s+dean\s+of\b"
    ]),
    ("Dean", "Faculty", [
        r"(?:现任|担任|职务\s*[:：]\s*)院长", r"\bdean\s+of\s+(?:the\s+)?(?:school|college|faculty)\b"
    ]),
    # 3. Research Scholars / Visiting Scholars / Research Staff
    ("Research Scholar", "Research Scholar", [
        r"\bresearch\s*scholar\b", r"\bvisiting\s*(?:scholar|researcher|professor|fellow)\b",
        r"\bresearch\s*associate\b", r"\bresearch\s*scientist\b", r"\bresearch\s*assistant\b",
        r"访问学者", r"研究学者", r"专职科研(?:人员)?", r"特聘副研究员", r"特聘研究员", r"科研助理"
    ]),
    # 4. Early-career Postdocs & PhD Students (only when person does NOT hold a Faculty rank!)
    ("Postdoctoral Researcher", "Postdoc", [
        r"\bpostdoc(?:toral)?\s*(?:researcher|fellow|scholar|associate)?\b",
        r"\bpost-?doc\b", r"在站博士后", r"师资博士后", r"博士后"
    ]),
    ("PhD Student", "PhD Student", [
        r"\bph\.?d\.?\s*(?:student|candidate|researcher|scholar)\b",
        r"\bdoctoral\s*(?:student|candidate)\b",
        r"在读博士", r"博士研究生", r"博士生(?!导师)", r"直博生", r"硕博连读"
    ]),
    ("Master Student", "Master Student", [
        r"\bmaster['’]?s?\s*(?:student|candidate)\b",
        r"\bm\.?s\.?\s*student\b",
        r"在读硕士", r"硕士研究生", r"硕士生(?!导师)"
    ]),
]

LAB_LINK_KEYWORDS = (
    "group", "lab", "team", "members", "people", "phd", "postdoc",
    "课题组", "研究组", "研究团队", "团队成员", "实验室", "博士后", "博士生"
)

DEPT_KEYWORDS = [
    ("Department of Quantum Physics", ["quantum", "量子"]),
    ("Department of Photonics & Optics", ["photonics", "optics", "optical", "optoelectronic", "laser", "光电", "光学"]),
    ("Department of Applied Physics", ["applied physics", "应用物理"]),
    ("Department of Physics", ["physics", "物理"]),
    ("Department of Aerospace Engineering", ["aerospace", "aeronautic", "astronautic", "aviation", "航空", "航天"]),
    ("Department of Artificial Intelligence & Machine Learning", ["artificial intelligence", "machine learning", "人工智能"]),
    ("Department of Data Science", ["data science", "big data", "数据科学", "大数据"]),
    ("Department of Computational Science", ["computational", "计算科学"]),
    ("Department of Computer Science & Engineering", ["computer", "software", "计算机", "软件"]),
    ("Department of Electronics & Communication Engineering (ECE)", ["communication", "electronic", "microelectronics", "电子", "通信", "微电子"]),
    ("Department of Electrical & Electronics Engineering (EEE)", ["electrical and electronic", "electrical & electronic", "电子电气"]),
    ("Department of Electrical Engineering", ["electrical", "power", "电气", "电力"]),
    ("Department of Information Technology", ["information", "cyber", "信息", "网络空间"]),
    ("Department of Materials Science & Engineering", ["material", "材料"]),
    ("Department of Nanotechnology", ["nano", "纳米"]),
    ("Department of Mechatronics Engineering", ["mechatronic", "mechanical", "机电", "机械"]),
    ("Department of Robotics & Automation", ["robot", "automation", "control", "机器人", "自动化", "控制"]),
    ("Department of Chemistry", ["chemistry", "chemical", "化学", "化工"]),
    ("Department of Mathematics", ["math", "数学"]),
]

EMAIL_REGEX = re.compile(
    r"([a-zA-Z0-9._%+-]+(?:\s*(?:@|\[at\]|\(at\)|（at）|#|\s+at\s+)\s*)[a-zA-Z0-9.-]+\.(?:edu\.cn|ac\.cn|edu|org|com|cn|net))",
    re.IGNORECASE,
)

STRICT_EMAIL_RE = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$")

SESSION = requests.Session()
SESSION.headers.update(HEADERS)
ADAPTER = HTTPAdapter(pool_connections=MAX_WORKERS * 2, pool_maxsize=MAX_WORKERS * 2, max_retries=1)
SESSION.mount("http://", ADAPTER)
SESSION.mount("https://", ADAPTER)


def get_root_domain(url: str) -> str:
    host = urllib.parse.urlparse(url).netloc.lower().split(":")[0]
    parts = host.split(".")
    if len(parts) >= 3 and parts[-2] in ("edu", "ac", "gov", "org", "com") and parts[-1] == "cn":
        return ".".join(parts[-3:])
    return ".".join(parts[-2:]) if len(parts) >= 2 else host


def extract_clean_emails(raw_string: str) -> list[str]:
    if not raw_string:
        return []
    decoded = urllib.parse.unquote(str(raw_string))
    decoded = re.sub(r"[\r\n\t]+", "", decoded)
    parts = re.split(r"[;；、,/|]+|\s{2,}", decoded)
    valid = []
    seen = set()
    for part in parts:
        norm = re.sub(r"\s*(?:\[at\]|\(at\)|（at）|#|\s+at\s+)\s*", "@", part.strip(), flags=re.IGNORECASE)
        norm = re.sub(r"\s*@\s*", "@", norm).lower().rstrip(".,;:)")
        candidates = EMAIL_REGEX.findall(norm) if "@" in norm else []
        if not candidates and STRICT_EMAIL_RE.fullmatch(norm):
            candidates = [norm]
        for cand in candidates:
            em = re.sub(r"\s+", "", cand).lower().rstrip(".,;:)")
            if em not in seen and is_personal_email(em):
                seen.add(em)
                valid.append(em)
    return valid


def is_personal_email(email: str) -> bool:
    low = str(email or "").strip().lower()
    if not STRICT_EMAIL_RE.fullmatch(low):
        return False
    if low.endswith((".edu.com", ".edn.cn", "@yahoo.com.cn", "126.com.cn")):
        return False
    if any(bad in low for bad in BAD_EMAIL_SUBSTRINGS):
        return False
    local, _ = low.split("@", 1)
    if local in BAD_EMAIL_EXACT_LOCALS or len(local) < 2:
        return False
    if BAD_EMAIL_LOCAL_REGEX.search(local):
        return False
    if local.isdigit() and len(local) < 5:
        return False
    return True


def is_waf_html(html: str) -> bool:
    if not html or len(html) < 250:
        return True
    low = html.lower()
    if low.count("<a ") < 3 and "<script" in low:
        return True
    return any(m in low for m in ("__jsl_clearance", "challenge-platform", "cf-browser-verification"))


def clean_person_name(text: str) -> str:
    t = " ".join(str(text or "").strip().split())
    t = re.sub(
        r"^(?:教师英文名称|教师拼音名称|姓名|english name|name|professor|associate professor|assistant professor|prof\.?|dr\.?)\s*[:：]?\s*",
        "", t, flags=re.I
    )
    t = re.sub(r"\s*[\(（].*?[\)）]\s*$", "", t).strip(" ,;:-|")
    t = re.sub(
        r"\s*(?:教授|副教授|讲师|研究员|副研究员|助理教授|博士生导师|硕士生导师|博导|硕导|博士后|博士生|博士研究生|硕士生|高级工程师|院长|副院长|,?\s*Professor|,?\s*Associate Professor|,?\s*PhD).*$",
        "", t, flags=re.I
    ).strip(" ,;:-|")
    # Collapse single internal space inside Chinese names (e.g., "李 伟" -> "李伟")
    if re.fullmatch(r"[\u4e00-\u9fff]\s+[\u4e00-\u9fff]{1,2}", t):
        t = re.sub(r"\s+", "", t)
    if not t or len(t) < 2 or len(t) > 40:
        return ""
    low = t.lower()
    if low in JUNK_NAMES or t in JUNK_NAMES:
        return ""
    if any(ch in t for ch in ["@", "#", "http", "www.", ":", "：", "/", "\\", "|"]):
        return ""
    # Reject 4+ char Chinese nav phrases unless compound surname
    if re.fullmatch(r"[\u4e00-\u9fff]{4,}", t) and not t.startswith(CN_COMPOUND_SURNAMES):
        return ""
    if any(bad in low for bad in ("school of", "department of", "college of", "institute of", "university", "program", "campus", "journal", "about ", "research ", "outstanding talent", "international student")) or any(b in t for b in CN_NAV_JUNK):
        return ""
    if sum(c.isdigit() for c in t) > 0:
        return ""
    return t


def detect_designation_and_role(text: str, page_url: str = "") -> tuple[str, str]:
    """
    Fixed v3 role detector:
      1. Strips mailbox/award Dean noise AND CV recruitment/past-postdoc/past-PhD phrases.
      2. Scans the header/summary block (first 350 chars) FIRST so current title always beats bio text.
      3. Checks Faculty ranks BEFORE Postdoc/PhD Student so professors are never downgraded!
    """
    cleaned = str(text or "")
    for noise in DESIGNATION_NOISE_PATTERNS:
        cleaned = re.sub(noise, " ", cleaned, flags=re.IGNORECASE)

    # Pass A: Check top header / title area (first 350 chars) first
    header_slice = cleaned[:350]
    for desig, role_cat, pats in DESIGNATION_RULES:
        for pat in pats:
            if re.search(pat, header_slice, re.IGNORECASE):
                return desig, role_cat

    # Pass B: Check full bio slice (up to 2,000 chars)
    for desig, role_cat, pats in DESIGNATION_RULES:
        for pat in pats:
            if re.search(pat, cleaned[:2000], re.IGNORECASE):
                return desig, role_cat

    # Pass C: URL path hints (e.g., dedicated /postdoc/ or /bsh/ or /phd/ roster page)
    low_url = (page_url or "").lower()
    if any(k in low_url for k in ("postdoc", "bsh", "博士后")):
        return "Postdoctoral Researcher", "Postdoc"
    if any(k in low_url for k in ("phd", "doctoral", "bss", "博士生")):
        return "PhD Student", "PhD Student"
    if any(k in low_url for k in ("scholar", "researcher", "kyry", "zzky")):
        return "Research Scholar", "Research Scholar"

    return "Faculty Member", "Faculty"


def pick_best_department(candidate_depts: list, page_url: str, context_text: str) -> str:
    if len(candidate_depts) == 1:
        return candidate_depts[0]
    combined = f"{page_url} {context_text}".lower()
    for dept_name, kws in DEPT_KEYWORDS:
        if dept_name in candidate_depts and any(kw in combined for kw in kws):
            return dept_name
    return candidate_depts[0]


def fetch_html_requests(url: str) -> tuple[str, str, str]:
    try:
        r = SESSION.get(url, timeout=REQUEST_TIMEOUT, verify=False, allow_redirects=True)
        if r.status_code in (202, 403, 412, 521):
            return "", r.url, "waf"
        if r.status_code == 200 and len(r.text) > 250:
            r.encoding = r.apparent_encoding or "utf-8"
            if is_waf_html(r.text):
                return "", r.url, "waf"
            return r.text, r.url, "ok"
    except Exception:
        pass
    return "", url, "dead"


def init_waf_browser():
    from DrissionPage import ChromiumPage, ChromiumOptions

    co = ChromiumOptions()
    co.headless(BROWSER_HEADLESS)
    co.no_imgs(True)
    co.set_load_mode("normal")
    co.set_argument("--mute-audio")
    page = ChromiumPage(co)
    page.set.timeouts(base=18, page_load=22)
    page.set.blocked_urls([
        "*.png*", "*.jpg*", "*.jpeg*", "*.gif*",
        "*.webp*", "*.svg*", "*.ico*", "*.bmp*",
        "*.woff*", "*.woff2*", "*.ttf*", "*.eot*",
        "*.mp4*", "*.mp3*", "*.avi*", "*.pdf*"
    ])
    return page


def fetch_html_browser(url: str, page) -> tuple[str, str, str]:
    try:
        page.get(url)
        waited = 0.0
        while waited < WAF_MAX_WAIT_SEC:
            html = page.html or ""
            if not is_waf_html(html):
                time.sleep(0.8)
                return page.html or html, page.url or url, "ok"
            time.sleep(0.7)
            waited += 0.7
        html = page.html or ""
        return ("", page.url or url, "waf") if is_waf_html(html) else (html, page.url or url, "ok")
    except Exception:
        return "", url, "dead"


def find_next_page_url(soup: BeautifulSoup, base_url: str, root_domain: str, page_num: int) -> str:
    target_pn = f"pagenum={page_num + 1}"
    for a in soup.find_all("a", href=True):
        txt = a.get_text(" ", strip=True).lower()
        href = a["href"].strip()
        if not href or href.startswith(("javascript:", "#")):
            continue
        cand = urllib.parse.urljoin(base_url, href)
        if cand == base_url or get_root_domain(cand) != root_domain:
            continue
        if txt in ("next", "next page", "下一页", "下页", ">", "»") or target_pn in cand.lower():
            return cand
    return ""


def extract_contacts_from_list_page(html: str, page_url: str, univ: str, candidate_depts: list) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "header", "footer", "nav"]):
        tag.decompose()

    title_txt = soup.title.get_text(" ", strip=True) if soup.title else ""
    contacts = []
    seen = set()

    # Process innermost containers first (p, tr, li, article, then leaf divs) to avoid assigning 1 heading to multiple people
    for elem in soup.find_all(["tr", "li", "p", "article", "div"]):
        text = " ".join(elem.get_text(" ", strip=True).split())
        if len(text) < 5 or len(text) > 900:
            continue

        found_emails = []
        for a in elem.find_all("a", href=True):
            if a["href"].strip().lower().startswith("mailto:"):
                found_emails.extend(extract_clean_emails(a["href"].strip()[7:].split("?")[0]))
        found_emails.extend(extract_clean_emails(text))
        found_emails = list(dict.fromkeys(found_emails))
        if not found_emails:
            continue

        # Skip outer wrapper divs/articles that enclose > 2 distinct emails (multiple people's cards)
        if elem.name in ("div", "article") and len(found_emails) > 2:
            continue

        sec_heading = ""
        prev_h = elem.find_previous(["h2", "h3", "h4"])
        if prev_h:
            sec_heading = " ".join(prev_h.get_text(" ", strip=True).split())[:60]

        for email in found_emails:
            if email in seen:
                continue
            seen.add(email)

            name = ""
            if elem.name == "tr":
                for cell in elem.find_all(["td", "th"])[:2]:
                    name = clean_person_name(cell.get_text(" ", strip=True))
                    if name:
                        break
            if not name:
                for tag in elem.find_all(["h1", "h2", "h3", "h4", "strong", "b", "a"]):
                    name = clean_person_name(tag.get_text(" ", strip=True))
                    if name:
                        break
            if not name:
                for line in [l.strip() for l in elem.get_text("\n").split("\n") if l.strip()][:3]:
                    name = clean_person_name(line)
                    if name:
                        break

            # FIXED: drop blank-name rows so anonymous homepage/footer emails never enter output!
            if not name:
                continue

            desig, role_cat = detect_designation_and_role(f"{text} {sec_heading}", page_url)
            if role_cat == "Master Student" and not INCLUDE_MASTERS:
                continue

            contacts.append({
                "Name": name,
                "Role Category": role_cat,
                "Designation": desig,
                "Mail Id": email,
                "Department": pick_best_department(candidate_depts, page_url, f"{title_txt} {text}"),
                "University": univ,
                "Country": COUNTRY_NAME,
                "Source URL": page_url,
            })

    return contacts


def extract_profile_links(html: str, base_url: str, root_domain: str) -> list[tuple[str, str]]:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["header", "footer", "nav", "script", "style"]):
        tag.decompose()

    profiles = []
    seen = set()
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("javascript:", "mailto:", "#")):
            continue
        if any(href.lower().endswith(ext) for ext in (".pdf", ".doc", ".docx", ".jpg", ".png", ".zip")):
            continue
        full_url = urllib.parse.urljoin(base_url, href)
        if get_root_domain(full_url) != root_domain or full_url == base_url or full_url in seen:
            continue

        lbl = " ".join(a.get_text(" ", strip=True).split())
        name = clean_person_name(lbl)
        if not name:
            continue

        is_cn_name = bool(re.fullmatch(r"[\u4e00-\u9fff]{2,3}", name))
        is_en_name = bool(re.fullmatch(r"[A-Za-z][A-Za-z.\-']+(?:\s+[A-Za-z][A-Za-z.\-']+){1,2}", name))
        path_low = urllib.parse.urlparse(full_url).path.lower()
        looks_like_profile = ("scholat.com" in full_url.lower()) or any(k in path_low for k in ("/info/", "/zh_cn/", "/en/", "teacher", "faculty", "people", "szdw", "postdoc", "bsh", "team", "member", "content", ".htm", ".jsp"))

        if (is_cn_name or is_en_name) and looks_like_profile:
            seen.add(full_url)
            profiles.append((name, full_url))

    return profiles


def find_lab_links_on_profile(soup: BeautifulSoup, base_url: str, root_domain: str) -> list[str]:
    found = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("javascript:", "mailto:", "#")):
            continue
        if any(href.lower().endswith(ext) for ext in (".pdf", ".doc", ".docx", ".jpg", ".png", ".zip")):
            continue
        lbl = " ".join(a.get_text(" ", strip=True).split()).lower()
        full_url = urllib.parse.urljoin(base_url, href)
        if full_url == base_url or get_root_domain(full_url) != root_domain:
            continue
        if any(k in lbl or k in full_url.lower() for k in LAB_LINK_KEYWORDS):
            if not any(b in full_url.lower() for b in ("news", "notice", "login", "contact")):
                if full_url not in found:
                    found.append(full_url)
    return found[:2]


def parse_profile_html(html: str, final_url: str, default_name: str, univ: str, candidate_depts: list) -> tuple[dict | None, list[str]]:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "header", "footer", "nav"]):
        tag.decompose()

    root = get_root_domain(final_url)
    lab_urls = find_lab_links_on_profile(soup, final_url, root) if FOLLOW_LAB_LINKS else []

    email = ""
    for a in soup.find_all("a", href=True):
        if a["href"].strip().lower().startswith("mailto:"):
            ems = extract_clean_emails(a["href"].strip()[7:].split("?")[0])
            if ems:
                email = ems[0]
                break

    block_lines = []
    for tag in soup.find_all(["p", "tr", "li", "h1", "h2", "h3", "h4", "dd", "dt"]):
        line = " ".join(tag.get_text("", strip=False).split())
        if line:
            block_lines.append(line)
    full_text = "\n".join(block_lines) if block_lines else " ".join(soup.get_text(" ").split())

    if not email:
        m = re.search(r"(?:电子邮箱|邮件|e-?mail|邮箱)\s*[:：]?\s*([^\n\r]{5,90})", full_text, re.IGNORECASE)
        if m:
            ems = extract_clean_emails(m.group(1))
            if ems:
                email = ems[0]

    if not email:
        ems = extract_clean_emails(full_text)
        if ems:
            email = ems[0]

    if not email:
        return None, lab_urls

    name = ""
    nm = re.search(r"(?:教师英文名称|English Name|教师拼音名称|Name)\s*[:：]\s*([^\n\r]{2,40})", full_text, re.IGNORECASE)
    if nm:
        name = clean_person_name(nm.group(1))
    if not name and default_name:
        name = clean_person_name(default_name)
    if not name:
        for tag in soup.find_all(["h1", "h2", "h3", "title"], limit=4):
            cand = clean_person_name(tag.get_text(" ", strip=True))
            if cand:
                name = cand
                break

    if not name:
        return None, lab_urls

    desig, role_cat = detect_designation_and_role(full_text[:2000], final_url)
    if role_cat == "Master Student" and not INCLUDE_MASTERS:
        return None, lab_urls

    return {
        "Name": name,
        "Role Category": role_cat,
        "Designation": desig,
        "Mail Id": email,
        "Department": pick_best_department(candidate_depts, final_url, full_text[:1500]),
        "University": univ,
        "Country": COUNTRY_NAME,
        "Source URL": final_url,
    }, lab_urls


def process_job_requests(job: dict) -> tuple[list[dict], bool]:
    url, univ, depts, page_type = job["url"], job["univ"], job["depts"], job["page_type"]
    root = get_root_domain(url)

    extracted = []
    seen_emails = set()
    profile_queue = []
    seen_profiles = set()
    lab_queue = []
    seen_labs = set()

    current_url = url
    visited_pages = set()

    for page_num in range(1, MAX_LIST_PAGES_PER_URL + 1):
        if not current_url or current_url in visited_pages:
            break
        visited_pages.add(current_url)

        html, final_url, st = fetch_html_requests(current_url)
        if st == "waf" and page_num == 1:
            return [], True
        if st != "ok" or not html:
            break

        direct = extract_contacts_from_list_page(html, final_url, univ, depts)
        for c in direct:
            if c["Mail Id"] not in seen_emails:
                seen_emails.add(c["Mail Id"])
                extracted.append(c)

        # FIXED: Always collect profile links when a page has < 3 direct emails (fixes 1-email skip bug!)
        if page_type == "Profile Grid" or len(direct) < 3:
            for p_name, p_url in extract_profile_links(html, final_url, root):
                if p_url not in seen_profiles:
                    seen_profiles.add(p_url)
                    profile_queue.append((p_name, p_url))

        soup = BeautifulSoup(html, "html.parser")
        next_url = find_next_page_url(soup, final_url, root, page_num)
        if not next_url or len(profile_queue) >= MAX_PROFILES_PER_URL:
            break
        current_url = next_url

    if profile_queue and (page_type == "Profile Grid" or len(extracted) < 3):
        def _fetch_one(p_url, p_name):
            h, fu, st = fetch_html_requests(p_url)
            if st == "ok" and h:
                return parse_profile_html(h, fu, p_name, univ, depts)
            return None, []

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
            futs = [ex.submit(_fetch_one, pu, pn) for pn, pu in profile_queue[:MAX_PROFILES_PER_URL]]
            for fut in as_completed(futs):
                person, labs = fut.result()
                if person and person["Mail Id"] not in seen_emails:
                    seen_emails.add(person["Mail Id"])
                    extracted.append(person)
                for lu in labs:
                    if lu not in seen_labs and lu not in visited_pages:
                        seen_labs.add(lu)
                        lab_queue.append(lu)

    if FOLLOW_LAB_LINKS and lab_queue:
        def _fetch_lab(lu):
            h, fu, st = fetch_html_requests(lu)
            if st == "ok" and h:
                return extract_contacts_from_list_page(h, fu, univ, depts)
            return []

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
            futs = [ex.submit(_fetch_lab, lu) for lu in lab_queue[:MAX_LAB_HOPS_PER_URL]]
            for fut in as_completed(futs):
                for c in fut.result():
                    if c["Mail Id"] not in seen_emails:
                        seen_emails.add(c["Mail Id"])
                        extracted.append(c)

    return extracted, False


def process_job_browser(job: dict, page) -> list[dict]:
    url, univ, depts, page_type = job["url"], job["univ"], job["depts"], job["page_type"]
    root = get_root_domain(url)

    extracted = []
    seen_emails = set()
    profile_queue = []
    seen_profiles = set()

    current_url = url
    visited_pages = set()

    for page_num in range(1, MAX_LIST_PAGES_WAF + 1):
        if not current_url or current_url in visited_pages:
            break
        visited_pages.add(current_url)

        html, final_url, st = fetch_html_browser(current_url, page)
        if st != "ok" or not html:
            break

        direct = extract_contacts_from_list_page(html, final_url, univ, depts)
        for c in direct:
            if c["Mail Id"] not in seen_emails:
                seen_emails.add(c["Mail Id"])
                extracted.append(c)

        # FIXED: Always collect profile links when direct < 3!
        if page_type == "Profile Grid" or len(direct) < 3:
            for p_name, p_url in extract_profile_links(html, final_url, root):
                if p_url not in seen_profiles:
                    seen_profiles.add(p_url)
                    profile_queue.append((p_name, p_url))

        soup = BeautifulSoup(html, "html.parser")
        next_url = find_next_page_url(soup, final_url, root, page_num)
        if not next_url or len(profile_queue) >= MAX_PROFILES_WAF:
            break
        current_url = next_url

    if profile_queue and (page_type == "Profile Grid" or len(extracted) < 3):
        for p_name, p_url in profile_queue[:MAX_PROFILES_WAF]:
            h, fu, st = fetch_html_browser(p_url, page)
            if st == "ok" and h:
                person, _ = parse_profile_html(h, fu, p_name, univ, depts)
                if person and person["Mail Id"] not in seen_emails:
                    seen_emails.add(person["Mail Id"])
                    extracted.append(person)

    return extracted


def make_safe_sheet_name(dept_name: str, used_names: set) -> str:
    short = dept_name.replace("Department of ", "").strip()
    short = re.sub(r"[\\/*?:\[\]]", "", short)[:31].strip() or "Other"
    base = short
    counter = 1
    while short.lower() in used_names:
        suffix = f"_{counter}"
        short = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.add(short.lower())
    return short


def save_contacts_excel(contacts_by_email: dict, output_path: str):
    if not contacts_by_email:
        return
    cols = ["Name", "Role Category", "Designation", "Mail Id", "Department", "University", "Country", "Source URL"]
    df = pd.DataFrame(list(contacts_by_email.values()), columns=cols)
    df = df.sort_values(by=["Department", "Role Category", "University", "Name"]).reset_index(drop=True)

    wb = openpyxl.Workbook()
    NAVY, ZEBRA, WHITE, KPI, BORDER = "1B365D", "F4F7FA", "FFFFFF", "E6EEF7", "CBD5E1"
    header_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    zebra_fill = PatternFill(start_color=ZEBRA, end_color=ZEBRA, fill_type="solid")
    white_fill = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
    kpi_fill = PatternFill(start_color=KPI, end_color=KPI, fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    text_font = Font(name="Calibri", size=10, color="1E293B")
    bold_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    desig_font = Font(name="Calibri", size=10, bold=True, color=NAVY)
    link_font = Font(name="Calibri", size=10, color="0B5394", underline="single")
    thin = Side(style="thin", color=BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_sheet(ws, sub_df):
        for c_idx, h in enumerate(cols, 1):
            c = ws.cell(row=1, column=c_idx, value=h)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        ws.row_dimensions[1].height = 25

        for r_idx, row in enumerate(sub_df.itertuples(index=False), 2):
            fill = zebra_fill if r_idx % 2 == 0 else white_fill
            for c_idx, val in enumerate(row, 1):
                val_str = "" if pd.isna(val) else str(val)
                c = ws.cell(row=r_idx, column=c_idx, value=val_str)
                c.fill = fill
                c.border = border
                if c_idx == 2:
                    c.font = bold_font
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx == 3:
                    c.font = desig_font
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 4 and val_str:
                    c.hyperlink = f"mailto:{val_str}"
                    c.font = link_font
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 8 and val_str.startswith("http"):
                    c.hyperlink = val_str
                    c.font = link_font
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 7:
                    c.font = text_font
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.font = text_font
                    c.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[r_idx].height = 20

        widths = [22, 18, 26, 34, 48, 50, 12, 54]
        for c_idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:H{len(sub_df) + 1}"

    ws_all = wb.active
    ws_all.title = "All_Contacts"
    write_sheet(ws_all, df)

    ws_s = wb.create_sheet(title="Summary")
    ws_s["A1"] = "Stage 2 Multi-Tier Extracted Contacts — Summary"
    ws_s["A1"].font = Font(name="Calibri", size=14, bold=True, color=NAVY)
    ws_s.row_dimensions[1].height = 28

    last_r = len(df) + 1

    for c_idx, h in enumerate(["Department", "Contacts", "Share"], 1):
        c = ws_s.cell(row=3, column=c_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws_s.row_dimensions[3].height = 24

    dept_list = sorted(df["Department"].unique().tolist())
    tot_r = 4 + len(dept_list)
    for idx, d in enumerate(dept_list, 4):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        c1 = ws_s.cell(row=idx, column=1, value=d)
        c2 = ws_s.cell(row=idx, column=2, value=f'=COUNTIF(All_Contacts!$E$2:$E${last_r}, A{idx})')
        c3 = ws_s.cell(row=idx, column=3, value=f"=B{idx}/$B${tot_r}")
        for c in (c1, c2, c3):
            c.fill = fill
            c.border = border
        c1.font = text_font
        c2.font = bold_font
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = "#,##0"
        c3.font = text_font
        c3.alignment = Alignment(horizontal="right", vertical="center")
        c3.number_format = "0.0%"

    ws_s.cell(row=tot_r, column=1, value="TOTAL")
    ws_s.cell(row=tot_r, column=2, value=f"=SUM(B4:B{tot_r-1})")
    ws_s.cell(row=tot_r, column=3, value=f"=SUM(C4:C{tot_r-1})")
    for c_idx in range(1, 4):
        c = ws_s.cell(row=tot_r, column=c_idx)
        c.fill = kpi_fill
        c.border = border
        c.font = bold_font
        if c_idx == 2:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0"
        elif c_idx == 3:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.0%"

    for c_idx, h in enumerate(["Role Category", "Contacts", "Share"], 5):
        c = ws_s.cell(row=3, column=c_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    roles = df["Role Category"].value_counts().index.tolist()
    r_tot = 4 + len(roles)
    for idx, rc in enumerate(roles, 4):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        c1 = ws_s.cell(row=idx, column=5, value=rc)
        c2 = ws_s.cell(row=idx, column=6, value=f'=COUNTIF(All_Contacts!$B$2:$B${last_r}, E{idx})')
        c3 = ws_s.cell(row=idx, column=7, value=f"=F{idx}/$F${r_tot}")
        for c in (c1, c2, c3):
            c.fill = fill
            c.border = border
        c1.font = bold_font
        c2.font = bold_font
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = "#,##0"
        c3.font = text_font
        c3.alignment = Alignment(horizontal="right", vertical="center")
        c3.number_format = "0.0%"

    ws_s.cell(row=r_tot, column=5, value="TOTAL")
    ws_s.cell(row=r_tot, column=6, value=f"=SUM(F4:F{r_tot-1})")
    ws_s.cell(row=r_tot, column=7, value=f"=SUM(G4:G{r_tot-1})")
    for c_idx in range(5, 8):
        c = ws_s.cell(row=r_tot, column=c_idx)
        c.fill = kpi_fill
        c.border = border
        c.font = bold_font
        if c_idx == 6:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0"
        elif c_idx == 7:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.0%"

    ws_s.column_dimensions["A"].width = 50
    ws_s.column_dimensions["B"].width = 12
    ws_s.column_dimensions["C"].width = 12
    ws_s.column_dimensions["D"].width = 4
    ws_s.column_dimensions["E"].width = 22
    ws_s.column_dimensions["F"].width = 12
    ws_s.column_dimensions["G"].width = 12

    used_names = {"all_contacts", "summary"}
    for dept_name, dept_df in df.groupby("Department", sort=True):
        tab = make_safe_sheet_name(str(dept_name), used_names)
        ws_d = wb.create_sheet(title=tab)
        write_sheet(ws_d, dept_df.reset_index(drop=True))

    wb.save(output_path)


def main():
    start = time.time()
    df = pd.read_excel(MASTER_FILE, sheet_name="Department_URLs")
    df.columns = [str(c).strip() for c in df.columns]

    req_jobs = {}
    waf_jobs = {}
    skipped_rows = 0

    def queue_url(target_url, univ, dept, page_type, fetch_mode):
        bucket = waf_jobs if "Browser" in fetch_mode else req_jobs
        if target_url not in bucket:
            bucket[target_url] = {
                "url": target_url,
                "univ": univ,
                "depts": [dept],
                "page_type": page_type,
            }
        elif dept not in bucket[target_url]["depts"]:
            bucket[target_url]["depts"].append(dept)

    for _, row in df.iterrows():
        univ = str(row["University Name"]).strip()
        dept = str(row["Department"]).strip()
        auto_url = "" if pd.isna(row.get("Auto-Found URL")) else str(row.get("Auto-Found URL")).strip()
        manual_url = "" if pd.isna(row.get("Manual Override URL")) else str(row.get("Manual Override URL")).strip()
        sec_urls_raw = "" if ("Secondary People URLs" not in df.columns or pd.isna(row.get("Secondary People URLs"))) else str(row.get("Secondary People URLs")).strip()
        status = "" if pd.isna(row.get("Status")) else str(row.get("Status")).strip()
        page_type = "" if pd.isna(row.get("Page Type")) else str(row.get("Page Type")).strip()
        fetch_mode = "Requests" if ("Fetch Mode" not in df.columns or pd.isna(row.get("Fetch Mode"))) else str(row.get("Fetch Mode")).strip()

        final_url = manual_url if manual_url.startswith("http") else auto_url
        if not final_url.startswith("http"):
            skipped_rows += 1
            continue
        if not (status.startswith("OK") or manual_url.startswith("http")):
            skipped_rows += 1
            continue

        queue_url(final_url, univ, dept, page_type if not manual_url else "Unknown", fetch_mode)

        if sec_urls_raw:
            for sec_u in [u.strip() for u in sec_urls_raw.split("|") if u.strip().startswith("http")]:
                queue_url(sec_u, univ, dept, "Unknown", fetch_mode)

    req_list = list(req_jobs.values())
    waf_list = list(waf_jobs.values())
    print(f"Stage 2 v3: {len(req_list)} fast-request URLs | {len(waf_list)} browser-WAF URLs | skipped {skipped_rows} non-OK rows.")

    contacts_by_email = {}

    for idx, job in enumerate(req_list, 1):
        print(f"[Pass 1: {idx}/{len(req_list)}] {job['univ']} | {job['url']}")
        try:
            found, hit_waf = process_job_requests(job)
            if hit_waf:
                print("   -> Hit WAF! Queued for Pass 2 (Browser)")
                if job["url"] not in waf_jobs:
                    waf_jobs[job["url"]] = job
                    waf_list.append(job)
                continue
            added = 0
            for c in found:
                if c["Mail Id"] not in contacts_by_email:
                    contacts_by_email[c["Mail Id"]] = c
                    added += 1
            print(f"   -> +{added} new contacts (Total saved: {len(contacts_by_email)})")
        except Exception as e:
            print(f"   -> Error: {e}")

        if idx % 3 == 0:
            save_contacts_excel(contacts_by_email, OUTPUT_FILE)

    save_contacts_excel(contacts_by_email, OUTPUT_FILE)

    if USE_BROWSER_FOR_WAF and waf_list:
        print(f"\nPass 2 (Browser WAF): Extracting {len(waf_list)} WAF-protected URLs...")
        page = None
        try:
            page = init_waf_browser()
            for idx, job in enumerate(waf_list, 1):
                print(f"[Pass 2: {idx}/{len(waf_list)}] {job['univ']} | {job['url']}")
                try:
                    found = process_job_browser(job, page)
                    added = 0
                    for c in found:
                        if c["Mail Id"] not in contacts_by_email:
                            contacts_by_email[c["Mail Id"]] = c
                            added += 1
                    print(f"   -> +{added} new contacts (Total saved: {len(contacts_by_email)})")
                except Exception as e:
                    print(f"   -> Error: {e}")
                if idx % 2 == 0:
                    save_contacts_excel(contacts_by_email, OUTPUT_FILE)
        except ImportError:
            print("  [Warning] DrissionPage not installed — skipping Pass 2.")
        finally:
            if page:
                page.quit()

    save_contacts_excel(contacts_by_email, OUTPUT_FILE)
    if contacts_by_email:
        role_counts = pd.Series([c["Role Category"] for c in contacts_by_email.values()]).value_counts()
        print("\nRole Category Breakdown:")
        for k, v in role_counts.items():
            print(f"  - {k}: {v}")
    print(f"\nStage 2 v3 finished in {time.time() - start:.1f}s! Saved {len(contacts_by_email)} unique contacts -> {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
