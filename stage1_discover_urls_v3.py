"""
stage1_discover_urls.py (v3 - Patched)
--------------------------------------
STAGE 1 (Multi-Tier): Builds and health-checks Department_URL_Master.xlsx
to discover Faculty, Postdoctoral Researchers, Research Scholars, and PhD Students / Lab pages.

Fixes in v3:
  1. Fixes the "1-Email Trap": requires >= 3 personal emails to mark a page as Table/List,
     and checks for Profile Grid links BEFORE falling back to 1-2 emails.
  2. Fixes Pass 2 Browser Cache collision: keys browser cache by (university, url) so one
     university can never inherit another university's URL.
  3. Adds `--retry-failed` mode: retries WAF/Blocked + Dead/Timeout + non-vocational
     Needs Manual JS pages (e.g., ZJUT, SIT, HRBUST, NYIST, WHUT, NCUT, ECUT) in Chrome
     without re-running rows that already succeeded!
  4. Expands Chinese office-mailbox and campus-menu filters so footer emails don't trigger
     false "OK - Emails" rows.

Usage:
    python stage1_discover_urls.py                # Full run (Pass 1 requests + Pass 2 WAF)
    python stage1_discover_urls.py --retry-waf    # Retry ONLY WAF/Blocked rows in Chrome
    python stage1_discover_urls.py --retry-failed # Retry WAF + Dead/Timeout + JS Needs Manual in Chrome
"""

import os
import re
import sys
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
from openpyxl.formatting.rule import CellIsRule

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ================= STAGE 1 CONFIG =================
INPUT_FILE = r""
INPUT_SHEET = "Tier1_Tracker"
MASTER_FILE = r""

TEST_LIMIT_UNIVS = None         # Set to 5 for a quick test, or None for all universities
ONLY_UNIVERSITIES = []          # Or list specific university names to test

MAX_WORKERS = 15                # Parallel threads for Pass 1 (requests)
REQUEST_TIMEOUT = 12            # Seconds per HTTP request
MAX_SECONDARY_URLS = 2          # Extra Postdoc / Lab / PhD URLs saved per department row
MIN_EMAILS_FOR_TABLE = 3        # Require >= 3 personal emails before classifying as Table/List

# Pass 2: DrissionPage Chrome solver
USE_BROWSER_FOR_WAF = True
BROWSER_HEADLESS = False        # False is required to pass Chinese RuiSu JS WAF challenges
WAF_MAX_WAIT_SEC = 10.0         # Seconds to wait for JS WAF / AJAX roster to render
SKIP_VOCATIONAL_ON_RETRY = True # Skips Vocational colleges during --retry-failed to save time
# ==================================================

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36"
}

DEPT_MATCH_RULES = {
    "Department of Quantum Physics": ["quantum", "量子", "physics", "物理"],
    "Department of Photonics & Optics": ["photonics", "optics", "optical", "optoelectronic", "laser", "光电", "光学", "仪器"],
    "Department of Applied Physics": ["applied physics", "physics", "science", "物理", "理学院"],
    "Department of Physics": ["physics", "physical", "物理", "理学院"],
    "Department of Aerospace Engineering": ["aerospace", "aeronautic", "astronautic", "aviation", "航空", "航天", "宇航"],
    "Department of Artificial Intelligence & Machine Learning": ["artificial intelligence", "intelligence", "ai", "人工智能", "智能"],
    "Department of Data Science": ["data science", "big data", "computer", "数据", "计算机"],
    "Department of Computational Science": ["computational", "computer", "math", "计算", "数学", "计算机"],
    "Department of Computer Science & Engineering": ["computer", "software", "计算机", "软件"],
    "Department of Information Technology": ["information", "cyber", "network", "信息", "网络空间"],
    "Department of Electronics & Communication Engineering (ECE)": ["electronic", "communication", "microelectronics", "integrated circuit", "电子", "通信", "微电子", "集成电路"],
    "Department of Electrical & Electronics Engineering (EEE)": ["electrical", "electronic", "电气", "电子"],
    "Department of Electrical Engineering": ["electrical", "power", "电气", "电力"],
    "Department of Materials Science & Engineering": ["material", "metallurgy", "材料", "冶金"],
    "Department of Nanotechnology": ["nano", "micro", "material", "纳米", "微纳", "材料"],
    "Department of Mechatronics Engineering": ["mechatronic", "mechanical", "机电", "机械"],
    "Department of Robotics & Automation": ["robot", "automation", "control", "机器人", "自动化", "控制"],
    "Department of Chemistry": ["chemistry", "chemical", "化学", "化工"],
    "Department of Mathematics": ["math", "statistics", "数学", "统计", "理学院"],
}

FACULTY_PAGE_KEYWORDS = [
    "faculty", "people", "staff", "professor", "directory", "teachers",
    "szdw", "jsml", "jsfc", "qtjs", "teacher",
    "师资队伍", "师资力量", "师资", "教师名录", "教师队伍", "教职工", "导师队伍", "在职教师", "专任教师"
]

POSTDOC_RESEARCHER_KEYWORDS = [
    "postdoc", "post-doc", "researcher", "research scholar", "visiting scholar",
    "research staff", "fellow", "bsh", "kyry", "zzky",
    "博士后", "专职科研", "科研人员", "研究人员", "访问学者", "研究学者", "特聘研究员"
]

LAB_PHD_KEYWORDS = [
    "phd", "doctoral", "graduate student", "research group", "research team",
    "group member", "team member", "lab member", "members", "group", "team", "lab",
    "ktz", "yjtd", "tdcy", "bss",
    "课题组", "研究团队", "科研团队", "团队成员", "研究组", "博士生", "博士研究生", "研究生名录", "实验室成员"
]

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
    "jtdbaoweichu", "nnzyjob"
}

BAD_EMAIL_LOCAL_REGEX = re.compile(
    r"(?:bgs\d*|xzxx|baowei|yuanzhang|xysj|xyyz|yzyx|gcxy|job\d*|dzb|rlzyb)$",
    re.IGNORECASE,
)

BAD_EMAIL_SUBSTRINGS = (
    "webmaster@", "postmaster@", "noreply@", "no-reply@", "copyright@",
    "admission", "web@", "admin@", "office@"
)

CN_NAV_JUNK = (
    "学院", "大学", "通知", "新闻", "概况", "简介", "介绍", "机构", "领导", "历史",
    "沿革", "指南", "设置", "成员", "动态", "联系", "名录", "团队", "培养", "招生",
    "科研", "教学", "党建", "学生", "工作", "合作", "交流", "本科", "研究", "学术",
    "中心", "实验", "办公", "下载", "管理", "服务", "人才", "师资", "荣誉", "奖项",
    "平台", "学科", "专业", "课程", "就业", "校友", "国际", "工会", "制度", "规定",
    "信息", "公开", "文件", "公告", "活动", "风采", "文化", "建设", "发展", "招聘",
    "校园", "风光", "风景", "地图", "首页", "网站", "学校", "标识", "校标", "校徽",
    "访客", "入口", "职能", "部门", "智慧", "网络", "理政", "常用", "链接", "信箱",
    "书记", "院长", "教授", "讲师", "数学系", "物理系", "化学系", "后勤", "财务",
    "图书馆", "档案馆", "博物馆", "体育", "艺术", "校历", "交通", "邮箱", "电话",
    "主页", "易班", "治理", "结构", "党员", "应化系", "化工系", "材料系"
)

EMAIL_REGEX = re.compile(
    r"([a-zA-Z0-9._%+-]+(?:\s*(?:@|\[at\]|\(at\)|（at）|#|\s+at\s+)\s*)[a-zA-Z0-9.-]+\.(?:edu\.cn|ac\.cn|edu|org|com|cn))",
    re.IGNORECASE,
)

STRICT_EMAIL_RE = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$")

SESSION = requests.Session()
SESSION.headers.update(HEADERS)
ADAPTER = HTTPAdapter(pool_connections=MAX_WORKERS * 2, pool_maxsize=MAX_WORKERS * 2, max_retries=0)
SESSION.mount("http://", ADAPTER)
SESSION.mount("https://", ADAPTER)


def get_root_domain(url: str) -> str:
    host = urllib.parse.urlparse(url).netloc.lower().split(":")[0]
    parts = host.split(".")
    if len(parts) >= 3 and parts[-2] in ("edu", "ac", "gov", "org", "com") and parts[-1] == "cn":
        return ".".join(parts[-3:])
    return ".".join(parts[-2:]) if len(parts) >= 2 else host


def clean_email(raw: str) -> str:
    s = re.sub(r"[\r\n\t]+", "", str(raw or "")).strip()
    s = re.sub(r"\s*(?:\[at\]|\(at\)|（at）|#|\s+at\s+)\s*", "@", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*@\s*", "@", s)
    return s.lower().rstrip(".,;:)")


def is_personal_email(email: str) -> bool:
    low = clean_email(email)
    if not STRICT_EMAIL_RE.fullmatch(low):
        return False
    if low.endswith((".edu.com", ".edn.cn", "@yahoo.com.cn", ".126.com.cn")):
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
    if any(m in low for m in ("__jsl_clearance", "challenge-platform", "cf-browser-verification", "waf_check")):
        return True
    return False


def fetch_page_requests(url: str) -> tuple[str, str, str]:
    if not url or not url.startswith("http"):
        return "", url, "dead"
    try:
        r = SESSION.get(url, timeout=REQUEST_TIMEOUT, verify=False, allow_redirects=True)
        if r.status_code in (202, 403, 412, 521):
            return "", r.url, "waf"
        if r.status_code != 200:
            return "", r.url, "dead"
        r.encoding = r.apparent_encoding or "utf-8"
        txt = r.text or ""
        if is_waf_html(txt):
            return "", r.url, "waf"
        return txt, r.url, "ok"
    except Exception:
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


def fetch_page_browser(url: str, page) -> tuple[str, str, str]:
    if not url or not url.startswith("http"):
        return "", url, "dead"
    try:
        page.get(url)
        waited = 0.0
        while waited < WAF_MAX_WAIT_SEC:
            html = page.html or ""
            if not is_waf_html(html):
                # Give AJAX/JS rosters an extra 1.2s to render
                time.sleep(1.2)
                return page.html or html, page.url or url, "ok"
            time.sleep(0.8)
            waited += 0.8
        html = page.html or ""
        return ("", page.url or url, "waf") if is_waf_html(html) else (html, page.url or url, "ok")
    except Exception:
        return "", url, "dead"


def extract_links(html: str, base_url: str, root_domain: str) -> list[tuple[str, str]]:
    soup = BeautifulSoup(html, "html.parser")
    links = []
    seen = set()
    skip_exts = (".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip", ".rar", ".jpg", ".png", ".mp4")
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("javascript:", "mailto:", "#", "tel:")):
            continue
        if any(href.lower().endswith(ext) for ext in skip_exts):
            continue
        full_url = urllib.parse.urljoin(base_url, href)
        if get_root_domain(full_url) != root_domain or full_url in seen:
            continue
        label = " ".join(a.get_text(" ", strip=True).split())
        if len(label) > 95:
            continue
        seen.add(full_url)
        links.append((label, full_url))
    return links


def score_keywords(label: str, url: str, keywords: list[str]) -> int:
    low_lbl = label.lower()
    low_url = url.lower()
    score = 0
    for kw in keywords:
        if kw in low_lbl:
            score += 4
        if kw in low_url:
            score += 3
    if any(b in low_url or b in low_lbl for b in ("news", "notice", "login", "contact", "about", "recruit", "admission", "新闻", "通知", "招聘", "联系", "招生", "信箱")):
        score -= 6
    return score


def find_multi_tier_subpages(html: str, base_url: str) -> dict[str, str]:
    root = get_root_domain(base_url)
    links = extract_links(html, base_url, root)
    base_clean = base_url.rstrip("/")

    tiers = [
        ("faculty", FACULTY_PAGE_KEYWORDS),
        ("postdoc", POSTDOC_RESEARCHER_KEYWORDS),
        ("lab_phd", LAB_PHD_KEYWORDS),
    ]
    picked = {}
    used_urls = {base_clean}

    for tier_name, kws in tiers:
        best_url = ""
        best_score = 0
        for lbl, full_url in links:
            norm = full_url.rstrip("/")
            if norm in used_urls:
                continue
            sc = score_keywords(lbl, full_url, kws)
            if sc > best_score:
                best_score = sc
                best_url = full_url
        if best_score >= 3 and best_url:
            picked[tier_name] = best_url
            used_urls.add(best_url.rstrip("/"))

    return picked


def health_check_html(html: str, page_url: str) -> tuple[str, str, str]:
    """
    Fixed v3 health check:
      1. Requires >= MIN_EMAILS_FOR_TABLE (3) personal emails to classify as Table/List.
      2. Checks for Profile Grid (>= 5 person links) BEFORE accepting 1-2 stray emails,
         eliminating the 1-email footer trap!
    """
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "header", "footer", "nav"]):
        tag.decompose()

    # 1. Count personal emails
    emails = []
    seen_em = set()
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.lower().startswith("mailto:"):
            em = clean_email(href[7:].split("?")[0])
            if is_personal_email(em) and em not in seen_em:
                seen_em.add(em)
                emails.append(em)

    text = soup.get_text(" ")
    for raw in EMAIL_REGEX.findall(text):
        em = clean_email(raw)
        if is_personal_email(em) and em not in seen_em:
            seen_em.add(em)
            emails.append(em)

    if len(emails) >= MIN_EMAILS_FOR_TABLE:
        sample = ", ".join(emails[:2])
        return "Table/List", "OK - Emails", f"{len(emails)} emails found (e.g. {sample})"

    # 2. Check person profile links (Profile Grid layout)
    root = get_root_domain(page_url)
    profile_names = []
    seen_urls = set()
    skip_words = {
        "home", "more", "next", "prev", "back", "login", "search", "english", "chinese",
        "首页", "上一页", "下一页", "尾页", "更多", "详情", "返回", "师资队伍", "教师名录",
        "教授", "副教授", "讲师", "博士后", "研究员", "博士生", "硕士生", "研究生", "主页", "易班"
    }
    en_nav_junk = (
        "school", "college", "department", "university", "news", "notice", "about",
        "research", "talent", "overview", "contact", "guide", "history", "campus",
        "library", "portal", "admission", "student", "faculty", "staff", "people",
        "academic", "program", "event", "calendar", "office", "center", "institute"
    )
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("javascript:", "mailto:", "#")):
            continue
        full_url = urllib.parse.urljoin(page_url, href)
        if get_root_domain(full_url) != root or full_url in seen_urls or full_url == page_url:
            continue
        lbl = " ".join(a.get_text(" ", strip=True).split())
        if not lbl or len(lbl) < 2 or len(lbl) > 35:
            continue
        low_lbl = lbl.lower()
        if low_lbl in skip_words or any(c.isdigit() for c in lbl):
            continue
        if any(b in low_lbl for b in en_nav_junk) or any(b in lbl for b in CN_NAV_JUNK):
            continue

        is_cn_name = bool(re.fullmatch(r"[\u4e00-\u9fff]{2,3}", lbl))
        is_en_name = bool(re.fullmatch(r"[A-Za-z][A-Za-z.\-']+(?:\s+[A-Za-z][A-Za-z.\-']+){1,2}", lbl))
        path_low = urllib.parse.urlparse(full_url).path.lower()
        looks_like_profile = ("scholat.com" in full_url.lower()) or any(k in path_low for k in ("/info/", "/zh_cn/", "/en/", "teacher", "faculty", "people", "szdw", "postdoc", "bsh", "team", "member", "content", ".htm", ".jsp"))
        if (is_cn_name or is_en_name) and looks_like_profile:
            seen_urls.add(full_url)
            profile_names.append(lbl)

    if len(profile_names) >= 5:
        sample = ", ".join(profile_names[:3])
        return "Profile Grid", "OK - Profiles", f"{len(profile_names)} profile links (e.g. {sample})"

    # Require >= 2 emails if no profile grid was found (never trigger OK on a single footer email!)
    if len(emails) == 2:
        return "Table/List", "OK - Emails", f"2 emails found ({emails[0]}, {emails[1]})"

    if len(emails) == 1:
        return "Unknown", "Needs Manual", f"Only 1 stray email ({emails[0]}) — needs deeper faculty roster link"

    return "Unknown", "Needs Manual", "Page loaded, but no clear email table or people roster detected"


def discover_university_school_links(main_url: str, fetcher) -> tuple[list[tuple[str, str]], str]:
    html, final_url, state = fetcher(main_url)
    if state != "ok" or not html:
        return [], state
    root = get_root_domain(final_url)
    links = extract_links(html, final_url, root)

    dir_keywords = ("schools", "colleges", "academics", "faculty", "学院设置", "院系设置", "教学单位", "机构设置", "xylb", "xysz", "yxsz")
    extra_links = []
    for lbl, u in links:
        if any(k in lbl.lower() or k in u.lower() for k in dir_keywords):
            d_html, d_final, d_state = fetcher(u)
            if d_state == "ok" and d_html:
                extra_links.extend(extract_links(d_html, d_final, root))
                if len(extra_links) >= 40:
                    break

    return links + extra_links, "ok"


def pick_department_url_from_pool(dept_name: str, pool_links: list[tuple[str, str]]) -> str:
    keywords = DEPT_MATCH_RULES.get(dept_name, [dept_name.replace("Department of ", "").lower()])
    best_url = ""
    best_score = 0
    for lbl, u in pool_links:
        low_lbl = lbl.lower()
        low_url = u.lower()
        if any(b in low_url for b in ("/news", "notice", "xwzx", "article")):
            continue
        score = 0
        for kw in keywords:
            if kw in low_lbl:
                score += 4
            if kw in low_url:
                score += 2
        if any(s in low_lbl for s in ("school", "college", "department", "institute", "学院", "系", "研究院")):
            score += 2
        if score > best_score:
            best_score = score
            best_url = u
    return best_url if best_score >= 4 else ""


def inspect_and_refine_url(candidate_url: str, fallback_main_url: str, univ_pool: list, dept: str, fetcher, mode_label: str) -> tuple[str, str, str, str, str, str]:
    url_to_try = candidate_url
    if not url_to_try or url_to_try.rstrip("/") == (fallback_main_url or "").rstrip("/"):
        discovered = pick_department_url_from_pool(dept, univ_pool)
        if discovered:
            url_to_try = discovered

    if not url_to_try:
        return fallback_main_url, "", "Unknown", "Needs Manual", "No department URL found automatically", mode_label

    html, final_url, state = fetcher(url_to_try)
    if state == "waf":
        return url_to_try, "", "Unknown", "WAF/Blocked", "Blocked by JS WAF / 403", "Browser (WAF)"
    if state == "dead":
        return url_to_try, "", "Unknown", "Dead/Timeout", "Timeout or unreachable", mode_label

    subpages = find_multi_tier_subpages(html, final_url)
    secondary_list = []
    for tier in ("postdoc", "lab_phd"):
        if tier in subpages and subpages[tier].rstrip("/") != final_url.rstrip("/"):
            secondary_list.append(subpages[tier])
    secondary_str = " | ".join(secondary_list[:MAX_SECONDARY_URLS])

    page_type, status, note = health_check_html(html, final_url)
    if status.startswith("OK"):
        extra_tag = f" (+{len(secondary_list[:MAX_SECONDARY_URLS])} Postdoc/Lab URL)" if secondary_list else ""
        suffix = " [Solved via Browser]" if mode_label == "Browser (WAF)" else ""
        return final_url, secondary_str, page_type, status, f"{note}{extra_tag}{suffix}", mode_label

    # Drill 1 hop down to Faculty / Postdoc / Lab subpage
    for tier in ("faculty", "postdoc", "lab_phd"):
        sub_url = subpages.get(tier)
        if not sub_url:
            continue
        s_html, s_final, s_state = fetcher(sub_url)
        if s_state == "ok" and s_html:
            s_type, s_status, s_note = health_check_html(s_html, s_final)
            more_subs = find_multi_tier_subpages(s_html, s_final)
            for t2 in ("postdoc", "lab_phd"):
                cand2 = more_subs.get(t2)
                if cand2 and cand2.rstrip("/") != s_final.rstrip("/") and cand2 not in secondary_list:
                    secondary_list.append(cand2)
            secondary_list = [u for u in secondary_list if u.rstrip("/") != s_final.rstrip("/")]
            secondary_str = " | ".join(secondary_list[:MAX_SECONDARY_URLS])
            suffix = " [Solved via Browser]" if mode_label == "Browser (WAF)" else ""
            if s_status.startswith("OK"):
                extra_tag = f" (+{len(secondary_list[:MAX_SECONDARY_URLS])} Postdoc/Lab URL)" if secondary_list else ""
                return s_final, secondary_str, s_type, s_status, f"{s_note}{extra_tag}{suffix}", mode_label
        elif s_state == "waf":
            return sub_url, secondary_str, "Unknown", "WAF/Blocked", "Faculty subpage blocked by WAF", "Browser (WAF)"

    suffix = " [Checked via Browser]" if mode_label == "Browser (WAF)" else ""
    return final_url, secondary_str, page_type, status, f"{note}{suffix}", mode_label


def load_existing_manual_overrides(master_path: str) -> dict:
    overrides = {}
    if not os.path.exists(master_path):
        return overrides
    try:
        old_df = pd.read_excel(master_path, sheet_name="Department_URLs")
        for _, r in old_df.iterrows():
            u = str(r.get("University Name", "")).strip()
            d = str(r.get("Department", "")).strip()
            m = "" if pd.isna(r.get("Manual Override URL")) else str(r.get("Manual Override URL")).strip()
            if u and d and m.startswith("http"):
                overrides[(u, d)] = m
    except Exception:
        pass
    return overrides


def write_master_excel(records: list[dict], output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Department_URLs"

    cols = [
        "University Name",
        "Main Website URL",
        "Department",
        "Auto-Found URL",
        "Manual Override URL",
        "Final Target URL",
        "Secondary People URLs",
        "Page Type",
        "Status",
        "Sample / Notes",
        "Fetch Mode",
    ]

    NAVY, ZEBRA, WHITE, KPI, BORDER = "1B365D", "F4F7FA", "FFFFFF", "E6EEF7", "CBD5E1"
    header_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    zebra_fill = PatternFill(start_color=ZEBRA, end_color=ZEBRA, fill_type="solid")
    white_fill = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
    kpi_fill = PatternFill(start_color=KPI, end_color=KPI, fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    text_font = Font(name="Calibri", size=10, color="1E293B")
    bold_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    link_font = Font(name="Calibri", size=10, color="0B5394", underline="single")
    thin = Side(style="thin", color=BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, h in enumerate(cols, 1):
        c = ws.cell(row=1, column=c_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[1].height = 28

    for r_idx, rec in enumerate(records, 2):
        fill = zebra_fill if r_idx % 2 == 0 else white_fill
        formula_final = f'=IF(TRIM(E{r_idx})<>"", E{r_idx}, D{r_idx})'
        vals = [
            rec["University Name"],
            rec["Main Website URL"],
            rec["Department"],
            rec["Auto-Found URL"],
            rec["Manual Override URL"],
            formula_final,
            rec.get("Secondary People URLs", ""),
            rec["Page Type"],
            rec["Status"],
            rec["Sample / Notes"],
            rec.get("Fetch Mode", "Requests"),
        ]
        for c_idx, val in enumerate(vals, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.fill = fill
            c.border = border
            if c_idx in (2, 4, 5) and isinstance(val, str) and val.startswith("http"):
                c.hyperlink = val
                c.font = link_font
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (8, 9, 11):
                c.font = bold_font
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.font = text_font
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_idx].height = 21

    widths = [42, 34, 46, 50, 38, 50, 48, 16, 18, 52, 16]
    for c_idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "A2"
    last_r = len(records) + 1
    ws.auto_filter.ref = f"A1:K{last_r}"

    status_range = f"I2:I{last_r}"
    rules = [
        ('"OK - Emails"', "DCFCE7", "166534"),
        ('"OK - Profiles"', "DBEAFE", "1E40AF"),
        ('"WAF/Blocked"', "FEF3C7", "92400E"),
        ('"Dead/Timeout"', "FEE2E2", "991B1B"),
        ('"Needs Manual"', "F3F4F6", "374151"),
    ]
    for expr, bg, fg in rules:
        ws.conditional_formatting.add(
            status_range,
            CellIsRule(
                operator="equal",
                formula=[expr],
                fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                font=Font(name="Calibri", size=10, bold=True, color=fg),
            ),
        )

    ws_s = wb.create_sheet(title="Summary")
    ws_s["A1"] = "Stage 1 Multi-Tier URL Discovery & Health-Check Summary"
    ws_s["A1"].font = Font(name="Calibri", size=14, bold=True, color=NAVY)
    ws_s.row_dimensions[1].height = 28

    for c_idx, h in enumerate(["Status", "Rows", "Share"], 1):
        c = ws_s.cell(row=3, column=c_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws_s.row_dimensions[3].height = 24

    statuses = ["OK - Emails", "OK - Profiles", "WAF/Blocked", "Dead/Timeout", "Needs Manual"]
    tot_r = 4 + len(statuses)
    for idx, st in enumerate(statuses, 4):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        c1 = ws_s.cell(row=idx, column=1, value=st)
        c2 = ws_s.cell(row=idx, column=2, value=f'=COUNTIF(Department_URLs!$I$2:$I${last_r}, A{idx})')
        c3 = ws_s.cell(row=idx, column=3, value=f"=B{idx}/$B${tot_r}")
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
        ws_s.row_dimensions[idx].height = 21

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

    for c_idx, h in enumerate(["Metric", "Rows"], 5):
        c = ws_s.cell(row=3, column=c_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    extra_metrics = [
        ("Fetch Mode: Requests", f'=COUNTIF(Department_URLs!$K$2:$K${last_r}, "Requests")'),
        ("Fetch Mode: Browser (WAF)", f'=COUNTIF(Department_URLs!$K$2:$K${last_r}, "Browser (WAF)")'),
        ("Rows w/ Secondary Postdoc/Lab URLs", f'=COUNTIF(Department_URLs!$G$2:$G${last_r}, "http*")'),
    ]
    for idx, (lbl, fml) in enumerate(extra_metrics, 4):
        c1 = ws_s.cell(row=idx, column=5, value=lbl)
        c2 = ws_s.cell(row=idx, column=6, value=fml)
        c1.border = border
        c2.border = border
        c1.font = bold_font
        c2.font = bold_font
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = "#,##0"

    ws_s.column_dimensions["A"].width = 24
    ws_s.column_dimensions["B"].width = 12
    ws_s.column_dimensions["C"].width = 12
    ws_s.column_dimensions["D"].width = 4
    ws_s.column_dimensions["E"].width = 34
    ws_s.column_dimensions["F"].width = 12

    wb.save(output_path)


def is_vocational_univ(univ_name: str) -> bool:
    low = (univ_name or "").lower()
    return ("vocational" in low or "zhi ye" in low) and "normal" not in low


def run_browser_pass(records: list[dict], univ_pools: dict, main_urls_by_univ: dict, include_failed: bool = False):
    """
    Opens ONE DrissionPage Chrome window for:
      - include_failed=False: ONLY WAF/Blocked rows
      - include_failed=True : WAF/Blocked + Dead/Timeout + non-vocational Needs Manual (JS rosters)
    Keyed strictly by (university, target_url) to prevent cross-university cache collisions!
    """
    target_indices = []
    for i, r in enumerate(records):
        st = r["Status"]
        u = r["University Name"]
        if st == "WAF/Blocked":
            target_indices.append(i)
        elif include_failed and st in ("Dead/Timeout", "Needs Manual"):
            if SKIP_VOCATIONAL_ON_RETRY and is_vocational_univ(u):
                continue
            target_indices.append(i)

    if not target_indices:
        print("\nPass 2 (Browser): No matching rows to retry!")
        return

    target_univs = list(dict.fromkeys(records[i]["University Name"] for i in target_indices))
    mode_desc = "WAF + Timeout + JS Roster Solver" if include_failed else "WAF Solver"
    print(f"\nPass 2 ({mode_desc}): Retrying {len(target_indices)} rows across {len(target_univs)} universities...")

    page = None
    try:
        page = init_waf_browser()
        b_fetcher = lambda u: fetch_page_browser(u, page)

        for u in target_univs:
            m_url = main_urls_by_univ.get(u, "")
            if m_url and not univ_pools.get(u):
                print(f"  [Browser Portal Scan] {u} -> {m_url}")
                links, st = discover_university_school_links(m_url, b_fetcher)
                univ_pools[u] = links
                print(f"     -> Indexed {len(links)} internal links (state: {st})")

        # FIXED: cache key includes university name so one school never leaks URLs into another!
        b_cache = {}
        solved_count = 0
        for idx in target_indices:
            rec = records[idx]
            u = rec["University Name"]
            dept = rec["Department"]
            m_url = rec["Main Website URL"]
            manual_url = rec["Manual Override URL"]
            seed_url = manual_url or rec["Auto-Found URL"]

            # Guard against cross-domain corruption from older Master files
            if seed_url and m_url and get_root_domain(seed_url) != get_root_domain(m_url) and "scholat.com" not in seed_url and not manual_url:
                seed_url = m_url

            discovered_narrow = pick_department_url_from_pool(dept, univ_pools.get(u, []))
            effective_target = manual_url or (discovered_narrow if (not seed_url or seed_url.rstrip("/") == m_url.rstrip("/")) else seed_url)

            cache_key = (u, effective_target)
            if cache_key in b_cache:
                best_url, sec_str, p_type, st, note, f_mode = b_cache[cache_key]
            else:
                print(f"  [Browser Check] {u[:28]} | {dept.replace('Department of ', '')[:24]} -> {effective_target}")
                best_url, sec_str, p_type, st, note, f_mode = inspect_and_refine_url(
                    effective_target, m_url, univ_pools.get(u, []), dept, b_fetcher, "Browser (WAF)"
                )
                b_cache[cache_key] = (best_url, sec_str, p_type, st, note, f_mode)
                print(f"     -> {st} | {note[:70]}")

            rec["Auto-Found URL"] = best_url if not manual_url else rec["Auto-Found URL"]
            if sec_str:
                rec["Secondary People URLs"] = sec_str
            rec["Page Type"] = p_type
            rec["Status"] = st
            rec["Sample / Notes"] = note
            rec["Fetch Mode"] = "Browser (WAF)"
            if st.startswith("OK"):
                solved_count += 1

        print(f"  => Pass 2 solved {solved_count}/{len(target_indices)} rows!")
    except ImportError:
        print("  [Warning] DrissionPage not installed — skipping Pass 2 browser solver.")
    finally:
        if page:
            page.quit()


def run_retry_mode(include_failed: bool):
    if not os.path.exists(MASTER_FILE):
        print(f"File not found: {MASTER_FILE}. Run full Stage 1 first.")
        return
    start = time.time()
    df = pd.read_excel(MASTER_FILE, sheet_name="Department_URLs")
    df.columns = [str(c).strip() for c in df.columns]

    records = []
    main_urls_by_univ = {}
    for _, r in df.iterrows():
        u = str(r["University Name"]).strip()
        m_url = "" if pd.isna(r.get("Main Website URL")) else str(r.get("Main Website URL")).strip()
        if u not in main_urls_by_univ and m_url.startswith("http"):
            main_urls_by_univ[u] = m_url
        records.append({
            "University Name": u,
            "Main Website URL": m_url,
            "Department": str(r["Department"]).strip(),
            "Auto-Found URL": "" if pd.isna(r.get("Auto-Found URL")) else str(r.get("Auto-Found URL")).strip(),
            "Manual Override URL": "" if pd.isna(r.get("Manual Override URL")) else str(r.get("Manual Override URL")).strip(),
            "Secondary People URLs": "" if ("Secondary People URLs" not in df.columns or pd.isna(r.get("Secondary People URLs"))) else str(r.get("Secondary People URLs")).strip(),
            "Page Type": "" if pd.isna(r.get("Page Type")) else str(r.get("Page Type")).strip(),
            "Status": "" if pd.isna(r.get("Status")) else str(r.get("Status")).strip(),
            "Sample / Notes": "" if pd.isna(r.get("Sample / Notes")) else str(r.get("Sample / Notes")).strip(),
            "Fetch Mode": "Requests" if ("Fetch Mode" not in df.columns or pd.isna(r.get("Fetch Mode"))) else str(r.get("Fetch Mode")).strip(),
        })

    run_browser_pass(records, {}, main_urls_by_univ, include_failed=include_failed)
    write_master_excel(records, MASTER_FILE)

    st_counts = pd.Series([r["Status"] for r in records]).value_counts()
    print(f"\nRetry complete in {time.time() - start:.1f}s! Updated: {MASTER_FILE}")
    for k, v in st_counts.items():
        print(f"  - {k}: {v}")


def main():
    if "--retry-failed" in sys.argv:
        run_retry_mode(include_failed=True)
        return
    if "--retry-waf" in sys.argv:
        run_retry_mode(include_failed=False)
        return

    start = time.time()
    df = pd.read_excel(INPUT_FILE, sheet_name=INPUT_SHEET)
    df.columns = [str(c).strip() for c in df.columns]

    if ONLY_UNIVERSITIES:
        df = df[df["University Name"].isin(ONLY_UNIVERSITIES)].copy()
    elif TEST_LIMIT_UNIVS:
        first_univs = df["University Name"].drop_duplicates().head(TEST_LIMIT_UNIVS).tolist()
        df = df[df["University Name"].isin(first_univs)].copy()

    manual_overrides = load_existing_manual_overrides(MASTER_FILE)
    univs = df["University Name"].drop_duplicates().tolist()
    print(f"Stage 1 v3 (Pass 1 - Requests): Checking {len(df)} rows across {len(univs)} universities...")

    univ_pools = {}
    main_urls_by_univ = {}
    for _, r in df.iterrows():
        u = str(r["University Name"]).strip()
        m_url = str(r.get("Official University URL", "")).strip() if pd.notna(r.get("Official University URL")) else ""
        if u not in main_urls_by_univ and m_url.startswith("http"):
            main_urls_by_univ[u] = m_url

    with ThreadPoolExecutor(max_workers=min(MAX_WORKERS, max(1, len(univs)))) as ex:
        futs = {ex.submit(discover_university_school_links, main_urls_by_univ.get(u, ""), fetch_page_requests): u for u in univs}
        for fut in as_completed(futs):
            u = futs[fut]
            links, st = fut.result()
            univ_pools[u] = links
            print(f"  [Portal Scan] {u} -> {len(links)} links ({st})")

    cache_results = {}
    tasks = []
    for _, row in df.iterrows():
        u = str(row["University Name"]).strip()
        dept = str(row["Department"]).strip()
        main_url = main_urls_by_univ.get(u, "")
        seed_url = str(row.get("Verified Department URL", "")).strip() if pd.notna(row.get("Verified Department URL")) else ""
        manual_url = manual_overrides.get((u, dept), "")
        target_seed = manual_url or seed_url
        key = (u, dept, target_seed)
        if key not in cache_results:
            cache_results[key] = None
            tasks.append((key, target_seed, main_url, u, dept))

    print(f"\nHealth-checking {len(tasks)} targets + discovering Postdoc/Lab/PhD subpages ({MAX_WORKERS} threads)...")
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        fut_map = {
            ex.submit(inspect_and_refine_url, t_seed, m_url, univ_pools.get(u, []), dept, fetch_page_requests, "Requests"): key
            for (key, t_seed, m_url, u, dept) in tasks
        }
        done = 0
        for fut in as_completed(fut_map):
            done += 1
            key = fut_map[fut]
            cache_results[key] = fut.result()
            if done % 25 == 0 or done == len(tasks):
                print(f"  [{done}/{len(tasks)}] {key[0][:28]} | {key[1].replace('Department of ', '')[:24]} -> {cache_results[key][3]}")

    records = []
    for _, row in df.iterrows():
        u = str(row["University Name"]).strip()
        dept = str(row["Department"]).strip()
        main_url = main_urls_by_univ.get(u, "")
        seed_url = str(row.get("Verified Department URL", "")).strip() if pd.notna(row.get("Verified Department URL")) else ""
        manual_url = manual_overrides.get((u, dept), "")
        target_seed = manual_url or seed_url

        best_url, sec_str, p_type, st, note, f_mode = cache_results[(u, dept, target_seed)]
        records.append({
            "University Name": u,
            "Main Website URL": main_url,
            "Department": dept,
            "Auto-Found URL": best_url if not manual_url else seed_url,
            "Manual Override URL": manual_url,
            "Secondary People URLs": sec_str,
            "Page Type": p_type,
            "Status": st,
            "Sample / Notes": note,
            "Fetch Mode": f_mode,
        })

    write_master_excel(records, MASTER_FILE)

    if USE_BROWSER_FOR_WAF:
        run_browser_pass(records, univ_pools, main_urls_by_univ, include_failed=False)
        write_master_excel(records, MASTER_FILE)

    st_counts = pd.Series([r["Status"] for r in records]).value_counts()
    print(f"\nStage 1 complete in {time.time() - start:.1f}s! Saved: {MASTER_FILE}")
    print("\nFinal Status Breakdown:")
    for k, v in st_counts.items():
        print(f"  - {k}: {v}")
    print("\nTip: To unlock Dead/Timeout and JS-rendered rosters (e.g. ZJUT, SIT, HRBUST, NYIST), run:")
    print("     python stage1_discover_urls.py --retry-failed")


if __name__ == "__main__":
    main()
